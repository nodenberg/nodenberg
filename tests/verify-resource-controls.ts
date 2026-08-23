import assert from 'node:assert/strict';
import {
  assertPdfMemoryAvailable,
  PdfConversionCapacityError,
  PdfConversionLimiter,
  PdfConversionMemoryError,
  SofficeConverter,
} from '../src/lib/sofficeConverter';

async function verifyBoundedPdfQueue(): Promise<void> {
  const limiter = new PdfConversionLimiter({ maxConcurrent: 1, maxQueue: 1 });
  const firstRelease = await limiter.acquire();
  assert.deepEqual(limiter.getStats(), {
    active: 1,
    queued: 0,
    maxConcurrent: 1,
    maxQueue: 1,
  });

  const secondReleasePromise = limiter.acquire();
  assert.deepEqual(limiter.getStats(), {
    active: 1,
    queued: 1,
    maxConcurrent: 1,
    maxQueue: 1,
  });

  await assert.rejects(
    limiter.acquire(),
    (error: unknown) => error instanceof PdfConversionCapacityError && error.statusCode === 503
  );

  firstRelease();
  const secondRelease = await secondReleasePromise;
  assert.deepEqual(limiter.getStats(), {
    active: 1,
    queued: 0,
    maxConcurrent: 1,
    maxQueue: 1,
  });

  secondRelease();
  secondRelease();
  assert.deepEqual(limiter.getStats(), {
    active: 0,
    queued: 0,
    maxConcurrent: 1,
    maxQueue: 1,
  });
}

function verifyMemoryAdmissionControl(): void {
  assertPdfMemoryAvailable(99, 100);
  assert.throws(
    () => assertPdfMemoryAvailable(100, 100),
    (error: unknown) =>
      error instanceof PdfConversionMemoryError &&
      error.statusCode === 503 &&
      error.code === 'PDF_CONVERSION_MEMORY_LIMIT_EXCEEDED'
  );
}

async function verifyProcessTimeoutCleanup(): Promise<void> {
  if (process.platform === 'win32') {
    console.warn('process-group timeout test skipped on Windows without taskkill permission');
    return;
  }

  const converter = new SofficeConverter({
    sofficeCommand: process.execPath,
    tempDir: process.cwd(),
    timeout: 50,
  });
  const runProcess = (converter as unknown as {
    runProcess(args: string[], timeout: number): Promise<unknown>;
  }).runProcess.bind(converter);

  await assert.rejects(
    runProcess(['-e', 'setTimeout(() => {}, 1000)'], 50),
    /timed out after 50ms/
  );
}

verifyBoundedPdfQueue()
  .then(verifyProcessTimeoutCleanup)
  .then(verifyMemoryAdmissionControl)
  .then(() => console.log('resource controls verification passed'))
  .catch((error: unknown) => {
    console.error(error);
    process.exitCode = 1;
  });
