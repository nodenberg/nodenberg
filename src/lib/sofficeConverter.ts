import { ChildProcess, spawn } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { pathToFileURL } from 'url';

const MAX_OUTPUT_BYTES = 10 * 1024 * 1024;
const MAX_LOG_OUTPUT_BYTES = 4 * 1024;
const DEFAULT_TIMEOUT_MS = 30_000;
const DEFAULT_MAX_CONCURRENT_CONVERSIONS = 1;
const DEFAULT_MAX_QUEUED_CONVERSIONS = 2;
const DEFAULT_MAX_RSS_MB = 640;
const DEFAULT_MAX_PDF_OUTPUT_MB = 32;
const PROCESS_CLEANUP_TIMEOUT_MS = 2_000;
const PROCESS_CLEANUP_POLL_MS = 50;
const SOFFICE_CHECK_CACHE_TTL_MS = 60_000;

export class PdfConversionCapacityError extends Error {
  readonly code = 'PDF_CONVERSION_CAPACITY_EXCEEDED';
  readonly statusCode = 503;
  readonly active: number;
  readonly queued: number;
  readonly maxConcurrent: number;
  readonly maxQueue: number;

  constructor(active: number, queued: number, maxConcurrent: number, maxQueue: number) {
    super(
      `PDF conversion capacity exceeded (active=${active}, queued=${queued}, ` +
      `maxConcurrent=${maxConcurrent}, maxQueue=${maxQueue})`
    );
    this.name = 'PdfConversionCapacityError';
    this.active = active;
    this.queued = queued;
    this.maxConcurrent = maxConcurrent;
    this.maxQueue = maxQueue;
  }
}

export class PdfConversionMemoryError extends Error {
  readonly code = 'PDF_CONVERSION_MEMORY_LIMIT_EXCEEDED';
  readonly statusCode = 503;

  constructor(readonly rssBytes: number, readonly maxRssBytes: number) {
    super(
      `PDF conversion rejected because Node.js RSS is above the safety limit ` +
      `(rssBytes=${rssBytes}, maxRssBytes=${maxRssBytes})`
    );
    this.name = 'PdfConversionMemoryError';
  }
}

export class PdfConversionSafetyError extends Error {
  readonly code = 'PDF_CONVERSION_CLEANUP_UNSAFE';
  readonly statusCode = 503;

  constructor(cause?: unknown) {
    super('PDF conversion is disabled because a previous LibreOffice process cleanup was not confirmed');
    this.name = 'PdfConversionSafetyError';
    if (cause !== undefined) (this as Error & { cause?: unknown }).cause = cause;
  }
}

export class PdfConversionOutputLimitError extends Error {
  readonly code = 'PDF_OUTPUT_LIMIT_EXCEEDED';
  readonly statusCode = 413;

  constructor(readonly outputBytes: number, readonly maxOutputBytes: number) {
    super(`Generated PDF exceeds the configured limit (bytes=${outputBytes}, maxBytes=${maxOutputBytes})`);
    this.name = 'PdfConversionOutputLimitError';
  }
}

export function isPdfConversionRejectedError(
  error: unknown
): error is PdfConversionCapacityError | PdfConversionMemoryError | PdfConversionSafetyError | PdfConversionOutputLimitError {
  return error instanceof PdfConversionCapacityError ||
    error instanceof PdfConversionMemoryError ||
    error instanceof PdfConversionSafetyError ||
    error instanceof PdfConversionOutputLimitError;
}

export interface PdfConversionLimiterOptions {
  maxConcurrent: number;
  maxQueue: number;
}

export interface PdfConversionLimiterStats {
  active: number;
  queued: number;
  maxConcurrent: number;
  maxQueue: number;
}

type Release = () => void;

interface Waiter {
  resolve: (release: Release) => void;
}

/**
 * Nodeプロセス内の全PDF変換で共有する有限容量の待ち行列。
 * 待ち行列へ入れない場合は即座に503へ変換できるエラーを返す。
 */
export class PdfConversionLimiter {
  private active = 0;
  private readonly waiters: Waiter[] = [];

  constructor(private readonly options: PdfConversionLimiterOptions) {
    if (!Number.isInteger(options.maxConcurrent) || options.maxConcurrent < 1) {
      throw new Error('maxConcurrent must be a positive integer');
    }
    if (!Number.isInteger(options.maxQueue) || options.maxQueue < 0) {
      throw new Error('maxQueue must be a non-negative integer');
    }
  }

  getStats(): PdfConversionLimiterStats {
    return {
      active: this.active,
      queued: this.waiters.length,
      maxConcurrent: this.options.maxConcurrent,
      maxQueue: this.options.maxQueue,
    };
  }

  async acquire(): Promise<Release> {
    if (this.active < this.options.maxConcurrent) {
      this.active += 1;
      return Promise.resolve(this.createRelease());
    }

    if (this.waiters.length >= this.options.maxQueue) {
      throw new PdfConversionCapacityError(
        this.active,
        this.waiters.length,
        this.options.maxConcurrent,
        this.options.maxQueue
      );
    }

    return new Promise<Release>((resolve) => {
      this.waiters.push({ resolve });
    });
  }

  private createRelease(): Release {
    let released = false;
    return () => {
      if (released) {
        return;
      }
      released = true;

      const waiter = this.waiters.shift();
      if (waiter) {
        waiter.resolve(this.createRelease());
        return;
      }

      this.active -= 1;
    };
  }
}

function readPositiveIntegerEnv(name: string, defaultValue: number, maxValue = Number.MAX_SAFE_INTEGER): number {
  const raw = process.env[name];
  if (raw === undefined || raw.trim() === '') {
    return defaultValue;
  }
  const value = Number(raw);
  if (!Number.isInteger(value) || value < 1 || value > maxValue) {
    throw new Error(`${name} must be an integer between 1 and ${maxValue}`);
  }
  return value;
}

function readNonNegativeIntegerEnv(name: string, defaultValue: number, maxValue = Number.MAX_SAFE_INTEGER): number {
  const raw = process.env[name];
  if (raw === undefined || raw.trim() === '') {
    return defaultValue;
  }
  const value = Number(raw);
  if (!Number.isInteger(value) || value < 0 || value > maxValue) {
    throw new Error(`${name} must be an integer between 0 and ${maxValue}`);
  }
  return value;
}

let processWideLimiter: PdfConversionLimiter | undefined;
let maxRssBytes: number | undefined;
let maxPdfOutputBytes: number | undefined;

function getProcessWideLimiter(): PdfConversionLimiter {
  if (!processWideLimiter) {
    processWideLimiter = new PdfConversionLimiter({
      maxConcurrent: readPositiveIntegerEnv(
        'PDF_MAX_CONCURRENCY',
        DEFAULT_MAX_CONCURRENT_CONVERSIONS,
        64
      ),
      maxQueue: readNonNegativeIntegerEnv('PDF_MAX_QUEUE', DEFAULT_MAX_QUEUED_CONVERSIONS, 1024),
    });
  }
  return processWideLimiter;
}

export function createConfiguredPdfConversionLimiter(): PdfConversionLimiter {
  return new PdfConversionLimiter({
    maxConcurrent: readPositiveIntegerEnv(
      'PDF_MAX_CONCURRENCY',
      DEFAULT_MAX_CONCURRENT_CONVERSIONS,
      64
    ),
    maxQueue: readNonNegativeIntegerEnv('PDF_MAX_QUEUE', DEFAULT_MAX_QUEUED_CONVERSIONS, 1024),
  });
}

function getMaxRssBytes(): number {
  if (maxRssBytes === undefined) {
    maxRssBytes = readPositiveIntegerEnv('PDF_MAX_RSS_MB', DEFAULT_MAX_RSS_MB, 1_048_576) * 1024 * 1024;
  }
  return maxRssBytes;
}

function getMaxPdfOutputBytes(): number {
  if (maxPdfOutputBytes === undefined) {
    maxPdfOutputBytes = readPositiveIntegerEnv(
      'PDF_MAX_OUTPUT_MB',
      DEFAULT_MAX_PDF_OUTPUT_MB,
      1024
    ) * 1024 * 1024;
  }
  return maxPdfOutputBytes;
}

export function assertPdfMemoryAvailable(rssBytes: number, limitBytes = getMaxRssBytes()): void {
  if (!Number.isFinite(rssBytes) || rssBytes < 0) {
    throw new Error('rssBytes must be a non-negative finite number');
  }
  if (!Number.isFinite(limitBytes) || limitBytes < 1) {
    throw new Error('limitBytes must be a positive finite number');
  }
  if (rssBytes >= limitBytes) {
    throw new PdfConversionMemoryError(rssBytes, limitBytes);
  }
}

interface InstallationStatus {
  installed: boolean;
  version: string;
  checkedAt: number;
}

const installationCache = new Map<string, InstallationStatus>();
const installationInFlight = new Map<string, Promise<InstallationStatus>>();

interface TrackedProcess {
  pid: number;
  groupId: number;
  command: string;
  startedAt: number;
}

const trackedProcesses = new Map<number, TrackedProcess>();
let cleanupFailures = 0;
let completedConversions = 0;
let failedConversions = 0;
let timedOutConversions = 0;
let memoryRejectedConversions = 0;
let cleanupBlocked = false;

interface LinuxProcessSnapshot {
  available: boolean;
  pids: number[];
  error?: string;
}

interface ProcessObservation {
  event: 'soffice.process.observation';
  phase: 'before-cleanup' | 'after-cleanup';
  rootPid: number;
  groupId: number;
  trackedPids: number[];
  trackedProcesses: Array<{
    pid: number;
    groupId: number;
    command: string;
    startedAt: number;
  }>;
  remainingPids: number[];
  procSelfTask: {
    available: boolean;
    count?: number;
    error?: string;
  };
  cgroupPids: {
    available: boolean;
    current?: number;
    max?: number | 'max';
    path?: string;
    error?: string;
  };
}

function readLinuxTaskCount(): ProcessObservation['procSelfTask'] {
  if (os.platform() !== 'linux') {
    return { available: false, error: 'not-linux' };
  }
  try {
    return { available: true, count: fs.readdirSync('/proc/self/task').length };
  } catch (error) {
    return {
      available: false,
      error: error instanceof Error ? error.message : String(error),
    };
  }
}

let cgroupPidsFilesCache: { current: string; max: string } | null | undefined;

function findCgroupPidsFiles(): { current: string; max: string } | undefined {
  if (cgroupPidsFilesCache !== undefined) return cgroupPidsFilesCache || undefined;
  const candidates = [
    '/sys/fs/cgroup',
    '/sys/fs/cgroup/pids',
  ];
  for (const base of candidates) {
    const current = path.join(base, 'pids.current');
    const max = path.join(base, 'pids.max');
    if (fs.existsSync(current) && fs.existsSync(max)) {
      cgroupPidsFilesCache = { current, max };
      return cgroupPidsFilesCache;
    }
  }

  try {
    const cgroup = fs.readFileSync('/proc/self/cgroup', 'utf8');
    const unifiedPath = cgroup
      .split(/\r?\n/)
      .map((line) => line.trim())
      .find((line) => line.startsWith('0::'))
      ?.slice(3);
    if (unifiedPath !== undefined) {
      const base = path.join('/sys/fs/cgroup', unifiedPath);
      const current = path.join(base, 'pids.current');
      const max = path.join(base, 'pids.max');
      if (fs.existsSync(current) && fs.existsSync(max)) {
        cgroupPidsFilesCache = { current, max };
        return cgroupPidsFilesCache;
      }
    }
  } catch {
    cgroupPidsFilesCache = null;
    return undefined;
  }

  cgroupPidsFilesCache = null;
  return undefined;
}

function readCgroupPids(): ProcessObservation['cgroupPids'] {
  if (os.platform() !== 'linux') {
    return { available: false, error: 'not-linux' };
  }

  const files = findCgroupPidsFiles();
  if (!files) {
    return { available: false, error: 'pids cgroup files are not available' };
  }

  try {
    const currentRaw = fs.readFileSync(files.current, 'utf8').trim();
    const maxRaw = fs.readFileSync(files.max, 'utf8').trim();
    const current = Number(currentRaw);
    if (!Number.isInteger(current) || current < 0) {
      throw new Error(`invalid pids.current value: ${currentRaw}`);
    }
    if (maxRaw === 'max') {
      return { available: true, current, max: 'max', path: path.dirname(files.current) };
    }
    const max = Number(maxRaw);
    if (!Number.isInteger(max) || max < 0) {
      throw new Error(`invalid pids.max value: ${maxRaw}`);
    }
    return { available: true, current, max, path: path.dirname(files.current) };
  } catch (error) {
    return {
      available: false,
      path: path.dirname(files.current),
      error: error instanceof Error ? error.message : String(error),
    };
  }
}

function readLinuxProcessGroup(groupId: number): LinuxProcessSnapshot {
  if (os.platform() !== 'linux') {
    return { available: false, pids: [], error: 'not-linux' };
  }

  try {
    const pids: number[] = [];
    for (const entry of fs.readdirSync('/proc')) {
      if (!/^\d+$/.test(entry)) {
        continue;
      }
      const statPath = path.join('/proc', entry, 'stat');
      try {
        const stat = fs.readFileSync(statPath, 'utf8');
        const closingParen = stat.lastIndexOf(')');
        if (closingParen < 0) {
          continue;
        }
        const fields = stat.slice(closingParen + 2).split(' ');
        // state, ppid, pgrp の順。commには空白や括弧が含まれるため末尾から分解する。
        const processGroupId = Number(fields[2]);
        if (processGroupId === groupId) {
          pids.push(Number(entry));
        }
      } catch {
        // プロセス終了と/proc読み取りが競合するため、そのPIDは次回観測に委ねる。
      }
    }
    return { available: true, pids: pids.sort((a, b) => a - b) };
  } catch (error) {
    return {
      available: false,
      pids: [],
      error: error instanceof Error ? error.message : String(error),
    };
  }
}

function isProcessAlive(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    return code !== 'ESRCH';
  }
}

function inspectProcessGroup(tracked: TrackedProcess): number[] {
  const linuxSnapshot = readLinuxProcessGroup(tracked.groupId);
  if (linuxSnapshot.available) {
    return linuxSnapshot.pids;
  }
  return isProcessAlive(tracked.pid) ? [tracked.pid] : [];
}

function logProcessObservation(
  phase: ProcessObservation['phase'],
  tracked: TrackedProcess,
  remainingPids: number[]
): void {
  const observation: ProcessObservation = {
    event: 'soffice.process.observation',
    phase,
    rootPid: tracked.pid,
    groupId: tracked.groupId,
    trackedPids: Array.from(trackedProcesses.keys()).sort((a, b) => a - b),
    trackedProcesses: Array.from(trackedProcesses.values()).map((process) => ({
      pid: process.pid,
      groupId: process.groupId,
      command: process.command,
      startedAt: process.startedAt,
    })),
    remainingPids,
    procSelfTask: readLinuxTaskCount(),
    cgroupPids: readCgroupPids(),
  };
  console.log(JSON.stringify(observation));
}

export interface PdfConversionHealth {
  limiter: PdfConversionLimiterStats;
  nodeMemory: { rssBytes: number; maxRssBytes: number; acceptingPdfConversions: boolean };
  managedSofficeProcesses: { count: number };
  counters: {
    completed: number;
    failed: number;
    timedOut: number;
    memoryRejected: number;
    cleanupFailures: number;
  };
  linuxThreads: ProcessObservation['procSelfTask'];
  cgroupPids: ProcessObservation['cgroupPids'];
  runtimeSafe: boolean;
}

export function getPdfConversionHealth(): PdfConversionHealth {
  const rssBytes = process.memoryUsage().rss;
  const rssLimit = getMaxRssBytes();
  return {
    limiter: getProcessWideLimiter().getStats(),
    nodeMemory: {
      rssBytes,
      maxRssBytes: rssLimit,
      acceptingPdfConversions: rssBytes < rssLimit,
    },
    managedSofficeProcesses: {
      count: trackedProcesses.size,
    },
    counters: {
      completed: completedConversions,
      failed: failedConversions,
      timedOut: timedOutConversions,
      memoryRejected: memoryRejectedConversions,
      cleanupFailures,
    },
    linuxThreads: readLinuxTaskCount(),
    cgroupPids: readCgroupPids(),
    runtimeSafe: !cleanupBlocked,
  };
}

export function assertPdfRuntimeSafe(): void {
  if (cleanupBlocked) throw new PdfConversionSafetyError();
}

export async function shutdownSofficeProcesses(): Promise<void> {
  cleanupBlocked = true;
  const failures: Error[] = [];
  await Promise.all(Array.from(trackedProcesses.values()).map(async (tracked) => {
    try {
      await terminateProcessGroup(tracked);
      await cleanupProcessGroup(tracked);
      trackedProcesses.delete(tracked.pid);
    } catch (error) {
      cleanupFailures += 1;
      failures.push(error instanceof Error ? error : new Error(String(error)));
    }
  }));
  if (failures.length > 0) {
    throw new Error(
      `Failed to clean up all LibreOffice processes during shutdown: ` +
      failures.map((error) => error.message).join('; ')
    );
  }
}

function waitFor(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

async function terminateProcessGroup(tracked: TrackedProcess): Promise<void> {
  if (os.platform() === 'win32') {
    const taskkill = spawn('taskkill', ['/PID', String(tracked.pid), '/T', '/F'], {
      stdio: 'ignore',
      windowsHide: true,
    });
    await new Promise<void>((resolve, reject) => {
      taskkill.once('error', reject);
      taskkill.once('close', (code) => {
        // taskkill returns a non-zero code when the process exited during cleanup.
        // The remaining-process observation below is authoritative in that case.
        if (code !== 0 && code !== 128 && isProcessAlive(tracked.pid)) {
          reject(new Error(`taskkill failed with exit code ${code}`));
          return;
        }
        resolve();
      });
    });
    return;
  }

  try {
    process.kill(-tracked.groupId, 'SIGTERM');
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code !== 'ESRCH') {
      throw error;
    }
  }

  await waitFor(100);
  if (inspectProcessGroup(tracked).length === 0) {
    return;
  }

  try {
    process.kill(-tracked.groupId, 'SIGKILL');
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code !== 'ESRCH') {
      throw error;
    }
  }
}

async function cleanupProcessGroup(tracked: TrackedProcess): Promise<void> {
  const before = inspectProcessGroup(tracked);
  logProcessObservation('before-cleanup', tracked, before);

  let remaining = inspectProcessGroup(tracked);
  let cleanupError: Error | undefined;
  try {
    if (before.length > 0) {
      await terminateProcessGroup(tracked);
    }

    const deadline = Date.now() + PROCESS_CLEANUP_TIMEOUT_MS;
    remaining = inspectProcessGroup(tracked);
    while (remaining.length > 0 && Date.now() < deadline) {
      await waitFor(PROCESS_CLEANUP_POLL_MS);
      remaining = inspectProcessGroup(tracked);
    }
  } catch (error) {
    cleanupError = error instanceof Error ? error : new Error(String(error));
    remaining = inspectProcessGroup(tracked);
  }

  logProcessObservation('after-cleanup', tracked, remaining);
  if (cleanupError) {
    throw new Error(`Failed to terminate soffice process group: ${cleanupError.message}`);
  }
  if (remaining.length > 0) {
    throw new Error(
      `LibreOffice process cleanup failed; remaining process IDs: ${remaining.join(', ')}`
    );
  }
}

interface SpawnResult {
  stdout: string;
  stderr: string;
  exitCode: number | null;
  signal: NodeJS.Signals | null;
  timedOut: boolean;
  outputLimitExceeded: boolean;
  spawnError?: Error;
}

function appendOutput(chunks: Buffer[], chunk: Buffer, currentSize: { value: number }): boolean {
  if (currentSize.value >= MAX_OUTPUT_BYTES) {
    return false;
  }
  const remaining = MAX_OUTPUT_BYTES - currentSize.value;
  const accepted = chunk.subarray(0, remaining);
  chunks.push(accepted);
  currentSize.value += accepted.length;
  return accepted.length === chunk.length;
}

function truncateForLog(value: string): string {
  const bytes = Buffer.from(value);
  if (bytes.length <= MAX_LOG_OUTPUT_BYTES) return value;
  return `${bytes.subarray(0, MAX_LOG_OUTPUT_BYTES).toString('utf8')}...[truncated]`;
}

export interface SofficeConversionOptions {
  /** LibreOfficeのsofficeコマンドのパス。 */
  sofficeCommand?: string;
  /** 一時ファイルを保存するディレクトリ。 */
  tempDir?: string;
  /** タイムアウト時間（ミリ秒）。デフォルトは30秒。 */
  timeout?: number;
  /** 既存互換の実行モード。通常はsimpleを使用する。 */
  executionMode?: 'simple' | 'cmd';
}

export class SofficeConverter {
  private sofficeCommand: string;
  private tempDir: string;
  private timeout: number;
  private executionMode: 'simple' | 'cmd';
  private readonly conversionLimiter = getProcessWideLimiter();

  constructor(options: SofficeConversionOptions = {}) {
    this.sofficeCommand = options.sofficeCommand || this.detectSofficeCommand();
    this.tempDir = options.tempDir || os.tmpdir();
    this.timeout = options.timeout ?? DEFAULT_TIMEOUT_MS;
    this.executionMode = options.executionMode || 'simple';
    if (!Number.isInteger(this.timeout) || this.timeout < 1) {
      throw new Error('timeout must be a positive integer');
    }
  }

  private validateConfiguredPaths(): void {
    if (!this.sofficeCommand || this.sofficeCommand.includes('\0')) {
      throw new Error('Invalid soffice command');
    }
    if (!this.tempDir || this.tempDir.includes('\0')) {
      throw new Error('Invalid temporary directory');
    }
  }

  private isSofficeDebugEnabled(): boolean {
    return process.env.DEBUG_SOFFICE_COMMAND === 'true';
  }

  /** headless実行時に最低限必要な環境変数を補う。 */
  private buildExecEnv(): NodeJS.ProcessEnv {
    return {
      ...process.env,
      HOME: process.env.HOME || this.tempDir,
      XDG_RUNTIME_DIR: process.env.XDG_RUNTIME_DIR || this.tempDir,
    };
  }

  private async runProcess(args: string[], timeout: number): Promise<SpawnResult> {
    this.validateConfiguredPaths();

    // shellを経由せず、設定された実行ファイルと引数をそのまま起動する。
    const child: ChildProcess = spawn(this.sofficeCommand, args, {
      cwd: this.tempDir,
      env: this.buildExecEnv(),
      stdio: ['ignore', 'pipe', 'pipe'],
      detached: os.platform() !== 'win32',
      windowsHide: true,
    });

    let tracked: TrackedProcess | undefined;
    if (child.pid) {
      tracked = {
        pid: child.pid,
        groupId: child.pid,
        command: this.sofficeCommand,
        startedAt: Date.now(),
      };
      trackedProcesses.set(tracked.pid, tracked);
    }

    const stdoutChunks: Buffer[] = [];
    const stderrChunks: Buffer[] = [];
    const stdoutSize = { value: 0 };
    const stderrSize = { value: 0 };
    let outputLimitExceeded = false;
    let timedOut = false;
    let spawnError: Error | undefined;
    let timeoutHandle: NodeJS.Timeout | undefined;
    let forcedCompletionHandle: NodeJS.Timeout | undefined;
    let terminationError: Error | undefined;
    let terminationPromise: Promise<void> | undefined;
    let scheduleForcedCompletion: (() => void) | undefined;

    const terminateOnce = (): void => {
      if (!tracked || terminationPromise) {
        return;
      }
      terminationPromise = terminateProcessGroup(tracked).catch((error: unknown) => {
        terminationError = error instanceof Error ? error : new Error(String(error));
      });
    };

    child.stdout?.on('data', (chunk: Buffer) => {
      if (!appendOutput(stdoutChunks, chunk, stdoutSize) && !outputLimitExceeded) {
        outputLimitExceeded = true;
        terminateOnce();
        scheduleForcedCompletion?.();
      }
    });
    child.stderr?.on('data', (chunk: Buffer) => {
      if (!appendOutput(stderrChunks, chunk, stderrSize) && !outputLimitExceeded) {
        outputLimitExceeded = true;
        terminateOnce();
        scheduleForcedCompletion?.();
      }
    });

    const result = await new Promise<SpawnResult>((resolve) => {
      let resolved = false;
      const resolveOnce = (value: SpawnResult): void => {
        if (resolved) {
          return;
        }
        resolved = true;
        resolve(value);
      };

      scheduleForcedCompletion = () => {
        if (forcedCompletionHandle) return;
        forcedCompletionHandle = setTimeout(() => {
          resolveOnce({
            stdout: Buffer.concat(stdoutChunks).toString('utf8'),
            stderr: Buffer.concat(stderrChunks).toString('utf8'),
            exitCode: null,
            signal: 'SIGKILL',
            timedOut,
            outputLimitExceeded,
            spawnError,
          });
        }, PROCESS_CLEANUP_TIMEOUT_MS + 500);
      };

      timeoutHandle = setTimeout(() => {
        timedOut = true;
        terminateOnce();
        scheduleForcedCompletion?.();
      }, timeout);

      child.once('error', (error) => {
        spawnError = error;
      });
      child.once('close', (exitCode, signal) => {
        if (timeoutHandle) {
          clearTimeout(timeoutHandle);
        }
        if (forcedCompletionHandle) {
          clearTimeout(forcedCompletionHandle);
        }
        resolveOnce({
          stdout: Buffer.concat(stdoutChunks).toString('utf8'),
          stderr: Buffer.concat(stderrChunks).toString('utf8'),
          exitCode,
          signal,
          timedOut,
          outputLimitExceeded,
          spawnError,
        });
      });
    });

    let cleanupConfirmed = false;
    try {
      if (!tracked) {
        throw result.spawnError || new Error('Failed to start soffice: process ID was not assigned');
      }
      if (terminationPromise) {
        await terminationPromise;
      }
      if (terminationError) {
        throw new Error(`Failed to terminate soffice process group: ${terminationError.message}`);
      }
      await cleanupProcessGroup(tracked);
      cleanupConfirmed = true;
    } catch (error) {
      if (tracked) {
        cleanupFailures += 1;
        cleanupBlocked = true;
      }
      throw new PdfConversionSafetyError(error);
    } finally {
      if (tracked && cleanupConfirmed) {
        trackedProcesses.delete(tracked.pid);
      }
    }

    if (result.timedOut) {
      const error = new Error(`LibreOffice conversion timed out after ${timeout}ms`);
      (error as Error & { code?: string }).code = 'SOFFICE_TIMEOUT';
      throw error;
    }
    if (result.outputLimitExceeded) {
      throw new Error(`LibreOffice output exceeded ${MAX_OUTPUT_BYTES} bytes`);
    }
    if (result.spawnError) {
      throw result.spawnError;
    }

    return result;
  }

  private installationCacheKey(): string {
    return `${this.executionMode}:${this.sofficeCommand}`;
  }

  private async probeSoffice(): Promise<InstallationStatus> {
    assertPdfRuntimeSafe();
    const result = await this.runProcess(['--version'], 5_000);
    const version = result.stdout.trim();
    const status: InstallationStatus = {
      installed: result.exitCode === 0 && (version.includes('LibreOffice') || version.includes('OpenOffice')),
      version,
      checkedAt: Date.now(),
    };
    return status;
  }

  private async logSofficeDebugContext(args: string[]): Promise<void> {
    if (!this.isSofficeDebugEnabled()) {
      return;
    }
    const cached = installationCache.get(this.installationCacheKey());
    console.log('[soffice-debug]', JSON.stringify({
      configuredCommand: this.sofficeCommand,
      executionMode: this.executionMode,
      version: cached?.version || '',
      versionCached: Boolean(cached),
      args,
      env: {
        HOME: this.buildExecEnv().HOME,
        XDG_RUNTIME_DIR: this.buildExecEnv().XDG_RUNTIME_DIR,
      },
    }));
  }

  /** sofficeコマンドのパスを検出。 */
  private detectSofficeCommand(): string {
    const platform = os.platform();
    if (platform === 'win32') {
      return 'C:\\Program Files\\LibreOffice\\program\\soffice.com';
    }
    if (platform === 'darwin') {
      return '/Applications/LibreOffice.app/Contents/MacOS/soffice';
    }
    return 'soffice';
  }

  /**
   * LibreOfficeがインストールされているか確認する。
   * 同一コマンドについては短時間キャッシュし、リクエストごとに--versionを起動しない。
   */
  async checkSofficeInstalled(): Promise<boolean> {
    const key = this.installationCacheKey();
    const cached = installationCache.get(key);
    if (cached && Date.now() - cached.checkedAt < SOFFICE_CHECK_CACHE_TTL_MS) {
      return cached.installed;
    }

    const inFlight = installationInFlight.get(key);
    if (inFlight) {
      try {
        return (await inFlight).installed;
      } catch {
        return false;
      }
    }

    const probe = this.probeSoffice();
    installationInFlight.set(key, probe);
    try {
      const status = await probe;
      installationCache.set(key, status);
      return status.installed;
    } catch (error) {
      console.error('Error checking soffice installation:', error);
      const status: InstallationStatus = {
        installed: false,
        version: '',
        checkedAt: Date.now(),
      };
      installationCache.set(key, status);
      return false;
    } finally {
      installationInFlight.delete(key);
    }
  }

  /** ExcelファイルをPDFに変換する。 */
  async convertExcelToPDF(excelBuffer: Buffer): Promise<Buffer> {
    assertPdfRuntimeSafe();
    try {
      assertPdfRuntimeSafe();
      assertPdfMemoryAvailable(process.memoryUsage().rss);
    } catch (error) {
      if (error instanceof PdfConversionMemoryError) {
        memoryRejectedConversions += 1;
      }
      throw error;
    }

    const isInstalled = await this.checkSofficeInstalled();
    if (!isInstalled) {
      throw new Error(
        `LibreOffice is not installed or not found at: ${this.sofficeCommand}\n` +
        'Please install LibreOffice from https://www.libreoffice.org/download/download/'
      );
    }

    const release = await this.conversionLimiter.acquire();
    let workDir: string | undefined;
    let succeeded = false;

    try {
      // 待機中にメモリが増える可能性があるため、実行枠取得後にも再確認する。
      assertPdfRuntimeSafe();
      assertPdfMemoryAvailable(process.memoryUsage().rss);
      workDir = fs.mkdtempSync(path.join(this.tempDir, 'soffice-'));
      const profileDir = path.join(workDir, 'profile');
      fs.mkdirSync(profileDir, { recursive: true });
      const inputFile = path.join(workDir, 'input.xlsx');
      fs.writeFileSync(inputFile, excelBuffer);

      const args = [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
        '--convert-to',
        'pdf',
        '--outdir',
        workDir,
        inputFile,
      ];
      const outputFile = path.join(workDir, 'input.pdf');

      await this.logSofficeDebugContext(args);
      if (this.isSofficeDebugEnabled()) {
        console.log('Executing soffice command:', this.sofficeCommand, args);
      }
      const result = await this.runProcess(args, this.timeout);

      if (this.isSofficeDebugEnabled()) {
        if (result.stderr) console.warn('soffice stderr:', truncateForLog(result.stderr));
        if (result.stdout) console.log('soffice stdout:', truncateForLog(result.stdout));
      }
      if (result.exitCode !== 0 && !fs.existsSync(outputFile)) {
        throw new Error(
          `soffice exited with code ${String(result.exitCode)}` +
          (result.stderr ? `: ${truncateForLog(result.stderr)}` : '')
        );
      }
      if (result.exitCode !== 0) {
        console.warn('soffice exited with a non-zero status, but PDF was generated successfully');
      }
      if (!fs.existsSync(outputFile)) {
        throw new Error('PDF file was not generated by soffice');
      }

      const outputBytes = fs.statSync(outputFile).size;
      const outputLimit = getMaxPdfOutputBytes();
      if (outputBytes > outputLimit) {
        throw new PdfConversionOutputLimitError(outputBytes, outputLimit);
      }
      const pdfBuffer = fs.readFileSync(outputFile);
      succeeded = true;
      return pdfBuffer;
    } catch (error) {
      failedConversions += 1;
      if ((error as Error & { code?: string }).code === 'SOFFICE_TIMEOUT') {
        timedOutConversions += 1;
      }
      if (error instanceof PdfConversionMemoryError) {
        memoryRejectedConversions += 1;
      }
      throw error;
    } finally {
      try {
        if (workDir) {
          try {
            fs.rmSync(workDir, { recursive: true, force: true });
          } catch (cleanupError) {
            if (succeeded) throw cleanupError;
            console.error('Failed to remove LibreOffice temporary directory after conversion error');
          }
        }
      } finally {
        if (succeeded) {
          completedConversions += 1;
        }
        release();
      }
    }
  }

  async convertBase64ExcelToPDF(base64Excel: string): Promise<string> {
    return (await this.convertExcelToPDF(Buffer.from(base64Excel, 'base64'))).toString('base64');
  }

  async convertMultipleExcelsToPDF(excelBuffers: Buffer[]): Promise<Buffer[]> {
    const results: Buffer[] = [];
    for (const buffer of excelBuffers) {
      results.push(await this.convertExcelToPDF(buffer));
    }
    return results;
  }

  setSofficeCommand(command: string): void {
    this.sofficeCommand = command;
  }

  getSofficeCommand(): string {
    return this.sofficeCommand;
  }

  async getLibreOfficeVersion(): Promise<string> {
    const key = this.installationCacheKey();
    const cached = installationCache.get(key);
    if (cached && Date.now() - cached.checkedAt < SOFFICE_CHECK_CACHE_TTL_MS) {
      if (!cached.installed) {
        throw new Error('Failed to get LibreOffice version');
      }
      return cached.version;
    }
    const status = await this.probeSoffice();
    installationCache.set(key, status);
    if (!status.installed) {
      throw new Error('Failed to get LibreOffice version');
    }
    return status.version;
  }

  setExecutionMode(mode: 'simple' | 'cmd'): void {
    this.executionMode = mode;
  }

  getExecutionMode(): 'simple' | 'cmd' {
    return this.executionMode;
  }
}
