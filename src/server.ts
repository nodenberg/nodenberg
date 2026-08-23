import 'dotenv/config';
import { createHash, timingSafeEqual } from 'crypto';
import express, { Request, Response, NextFunction } from 'express';
import cors, { CorsOptions } from 'cors';
import { ExcelGenerator } from './lib/excelGenerator';
import { PDFGenerator } from './lib/pdfGenerator';
import {
  assertPdfMemoryAvailable,
  assertPdfRuntimeSafe,
  createConfiguredPdfConversionLimiter,
  getPdfConversionHealth,
  isPdfConversionRejectedError,
  PdfConversionCapacityError,
  PdfConversionLimiter,
  shutdownSofficeProcesses,
} from './lib/sofficeConverter';
import { ExcelTemplateManager } from './lib/excelTemplateManager';
import { PrintLayoutOptions, validatePrintLayoutOptions } from './lib/placeholderReplacer';

const app = express();
const port = process.env.PORT || 3000;
const API_KEY = process.env.API_KEY;
const API_KEY_DIGEST = API_KEY ? createHash('sha256').update(API_KEY).digest() : undefined;
const CORS_ALLOWED_ORIGINS = new Set(
  (process.env.CORS_ALLOWED_ORIGINS || '')
    .split(',')
    .map((origin) => origin.trim())
    .filter(Boolean)
);
const API_MAX_CONCURRENCY = readIntegerSetting('API_MAX_CONCURRENCY', 2, 1, 64);
const API_MAX_QUEUE = readIntegerSetting('API_MAX_QUEUE', 4, 0, 1024);
const API_MAX_RSS_MB = readIntegerSetting('API_MAX_RSS_MB', 768, 64, 1_048_576);
const API_MAX_REQUEST_MB = readIntegerSetting('API_MAX_REQUEST_MB', 20, 1, 100);
const PDF_MAX_REQUEST_MB = readIntegerSetting('PDF_MAX_REQUEST_MB', 20, 1, 100);
const MAX_PDF_TIMEOUT_MS = readIntegerSetting('PDF_MAX_TIMEOUT_MS', 60_000, 1_000, 300_000);
const HTTP_REQUEST_TIMEOUT_MS = readIntegerSetting('HTTP_REQUEST_TIMEOUT_MS', 30_000, 1_000, 300_000);
const HTTP_HEADERS_TIMEOUT_MS = readIntegerSetting('HTTP_HEADERS_TIMEOUT_MS', 15_000, 1_000, 300_000);
const HTTP_SOCKET_TIMEOUT_MS = readIntegerSetting('HTTP_SOCKET_TIMEOUT_MS', 70_000, 1_000, 600_000);
if (HTTP_HEADERS_TIMEOUT_MS > HTTP_REQUEST_TIMEOUT_MS) {
  throw new Error('HTTP_HEADERS_TIMEOUT_MS must be less than or equal to HTTP_REQUEST_TIMEOUT_MS');
}
if (HTTP_SOCKET_TIMEOUT_MS < MAX_PDF_TIMEOUT_MS + 5_000) {
  throw new Error('HTTP_SOCKET_TIMEOUT_MS must be at least PDF_MAX_TIMEOUT_MS + 5000');
}
const apiRequestLimiter = new PdfConversionLimiter({
  maxConcurrent: API_MAX_CONCURRENCY,
  maxQueue: API_MAX_QUEUE,
});
const pdfRequestLimiter = createConfiguredPdfConversionLimiter();
// Expressの既定ルーティング（大文字小文字を区別せず、末尾スラッシュを許容）と一致させる。
const PDF_PATH_PATTERN = /^\/generate\/pdf(?:\/by-display-order)?\/?$/i;
const RESOURCE_LIMIT_ERROR = 'Resource limit exceeded';
const RESOURCE_LIMIT_CODE = 'RESOURCE_LIMIT_EXCEEDED';
let shuttingDown = false;

function readIntegerSetting(name: string, defaultValue: number, min: number, max: number): number {
  const raw = process.env[name];
  if (raw === undefined || raw.trim() === '') return defaultValue;
  const value = Number(raw);
  if (!Number.isInteger(value) || value < min || value > max) {
    throw new Error(`${name} must be an integer between ${min} and ${max}`);
  }
  return value;
}

function attachRequestPermit(
  res: Response,
  release: () => void,
  workStarted: () => boolean
): () => void {
  let released = false;
  const releaseOnce = () => {
    if (released) return;
    released = true;
    release();
  };
  res.once('finish', releaseOnce);
  res.once('close', () => {
    if (!workStarted()) releaseOnce();
  });
  return releaseOnce;
}

function logResourceLimitRejection(scope: string, error: unknown): void {
  const code = (error as Error & { code?: string }).code || 'UNKNOWN_RESOURCE_LIMIT';
  console.warn('Resource limit rejected request', {
    scope,
    code,
    details: error instanceof Error ? error.message : String(error),
  });
}

function sendResourceLimitExceeded(res: Response) {
  return res.status(503).json({
    error: RESOURCE_LIMIT_ERROR,
    code: RESOURCE_LIMIT_CODE,
    message: 'Server resource limits rejected the request. Retry later or contact the server administrator.',
  });
}

// Middleware
const corsOptions: CorsOptions = {
  origin(origin, callback) {
    const allowed = !origin || CORS_ALLOWED_ORIGINS.has(origin) || CORS_ALLOWED_ORIGINS.has('*');
    callback(null, allowed);
  },
  allowedHeaders: ['Content-Type', 'X-API-Key'],
};
app.use(cors(corsOptions));
// Preflight (OPTIONS) は API_KEY 認証の前に通す（ブラウザからの POST が CORS preflight になるため）
app.options(/.*/, cors(corsOptions));

// API Key Authentication Middleware (required)
const apiKeyAuth = (req: Request, res: Response, next: NextFunction) => {
  // Skip authentication for health check endpoint
  if (req.path === '/health') {
    return next();
  }
  // CORS preflight は API_KEY を付けないため、ここで止めるとブラウザからのリクエストが全滅する
  if (req.method === 'OPTIONS') {
    return next();
  }

  // Check if API_KEY is configured
  if (!API_KEY) {
    return res.status(500).json({
      error: 'Server Configuration Error',
      message: 'API_KEY is not configured on the server. Please set API_KEY in .env file.',
    });
  }

  // Check for API key in header
  const providedKey = req.headers['x-api-key'];

  const providedDigest = typeof providedKey === 'string'
    ? createHash('sha256').update(providedKey).digest()
    : undefined;
  if (!providedDigest || !API_KEY_DIGEST || !timingSafeEqual(providedDigest, API_KEY_DIGEST)) {
    return res.status(401).json({
      error: 'Unauthorized',
      message: 'Valid API key required. Provide it in the X-API-Key header.',
    });
  }

  next();
};

// Apply API key authentication to all routes
app.use(apiKeyAuth);

// 認証済みPOST全体を本文解析前に有限化し、Excel生成・テンプレート解析も含めて
// 大容量リクエストが無制限に同時展開されないようにする。
app.use(async (req: Request, res: Response, next: NextFunction) => {
  if (req.method !== 'POST' || PDF_PATH_PATTERN.test(req.path)) return next();

  let release: (() => void) | undefined;
  try {
    release = await apiRequestLimiter.acquire();
    if (shuttingDown) {
      release();
      return res.status(503).json({
        error: 'Server is shutting down',
        code: 'SERVER_SHUTTING_DOWN',
      });
    }
    const rssBytes = process.memoryUsage().rss;
    const maxRssBytes = API_MAX_RSS_MB * 1024 * 1024;
    if (rssBytes >= maxRssBytes) {
      release();
      logResourceLimitRejection('api-rss', new Error(`rssBytes=${rssBytes}, maxRssBytes=${maxRssBytes}`));
      return sendResourceLimitExceeded(res);
    }
  } catch (error) {
    release?.();
    if (error instanceof PdfConversionCapacityError) {
      logResourceLimitRejection('api-queue', error);
      return sendResourceLimitExceeded(res);
    }
    return next(error);
  }

  if (req.destroyed || res.destroyed) {
    release();
    return;
  }

  res.locals.apiWorkStarted = false;
  res.locals.apiRequestRelease = attachRequestPermit(
    res,
    release,
    () => res.locals.apiWorkStarted === true
  );
  next();
});

// PDFリクエストは本文をメモリへ展開する前に有限キューへ入れる。
// これにより、同時に多数の巨大Base64本文をJSON解析してOOMへ至る経路を抑止する。
app.use(async (req: Request, res: Response, next: NextFunction) => {
  if (req.method !== 'POST' || !PDF_PATH_PATTERN.test(req.path)) {
    return next();
  }

  let release: (() => void) | undefined;
  try {
    release = await pdfRequestLimiter.acquire();
    if (shuttingDown) {
      release();
      return res.status(503).json({
        error: 'Server is shutting down',
        code: 'SERVER_SHUTTING_DOWN',
      });
    }
    assertPdfRuntimeSafe();
    assertPdfMemoryAvailable(process.memoryUsage().rss);
  } catch (error) {
    release?.();
    if (isPdfConversionRejectedError(error)) {
      logResourceLimitRejection('pdf-admission', error);
      return sendResourceLimitExceeded(res);
    }
    return next(error);
  }

  // 待機中にクライアントが切断済みなら、取得した枠を直ちに返す。
  if (req.destroyed || res.destroyed) {
    release();
    return;
  }

  res.locals.pdfWorkStarted = false;
  res.locals.pdfRequestRelease = attachRequestPermit(
    res,
    release,
    () => res.locals.pdfWorkStarted === true
  );
  next();
});

// 認証・PDF容量制御を通過したリクエストだけ本文をメモリへ展開する。
const defaultJsonParser = express.json({ limit: `${API_MAX_REQUEST_MB}mb` });
const pdfJsonParser = express.json({ limit: `${PDF_MAX_REQUEST_MB}mb` });
app.use((req: Request, res: Response, next: NextFunction) => {
  const parser = req.method === 'POST' && PDF_PATH_PATTERN.test(req.path)
    ? pdfJsonParser
    : defaultJsonParser;
  parser(req, res, (error) => {
    if (!error && req.method === 'POST') res.locals.apiWorkStarted = true;
    next(error);
  });
});

// Error handling helper
const handleError = (res: Response, error: unknown, message: string) => {
  console.error(message, error);
  const errorCode = (error as Error & { code?: string }).code;
  const statusCode = isPdfConversionRejectedError(error)
    ? 503
    : errorCode === 'SOFFICE_TIMEOUT'
      ? 504
      : 500;
  const exposeDetails = (process.env.NODE_ENV !== 'production' && !isPdfConversionRejectedError(error)) ||
    errorCode === 'SOFFICE_TIMEOUT';
  if ((error as Error & { code?: string }).code === 'PDF_CONVERSION_CLEANUP_UNSAFE') {
    let restartTriggered = false;
    const restart = () => {
      if (restartTriggered) return;
      restartTriggered = true;
      void shutdown('PDF_CLEANUP_UNSAFE');
    };
    res.once('finish', restart);
    res.once('close', restart);
  }
  res.status(statusCode).json({
    error: isPdfConversionRejectedError(error) ? RESOURCE_LIMIT_ERROR : message,
    ...(exposeDetails ? { details: error instanceof Error ? error.message : String(error) } : {}),
    ...(isPdfConversionRejectedError(error)
      ? {
          code: RESOURCE_LIMIT_CODE,
          message: 'Server resource limits rejected the request. Retry later or contact the server administrator.',
        }
      : errorCode === 'SOFFICE_TIMEOUT'
        ? { code: errorCode }
        : {}),
  });
};

type SheetSelectBy = 'id' | 'name';

function parsePrintLayoutRequestOptions(body: any): { printLayout?: PrintLayoutOptions } {
  const rawOptions = body?.options;
  if (rawOptions === undefined || rawOptions === null) return {};

  if (typeof rawOptions !== 'object' || Array.isArray(rawOptions)) {
    throw new Error('Invalid options (must be an object)');
  }

  const allowedKeys = new Set(['printLayout']);
  const unsupportedKeys = Object.keys(rawOptions).filter((key) => !allowedKeys.has(key));
  if (unsupportedKeys.length > 0) {
    throw new Error(`Unsupported options: ${unsupportedKeys.join(', ')}`);
  }

  if (rawOptions.printLayout === undefined) return {};
  validatePrintLayoutOptions(rawOptions.printLayout);
  return { printLayout: rawOptions.printLayout };
}

function parsePdfRequestOptions(body: any): { timeout?: number; printLayout?: PrintLayoutOptions } {
  const rawOptions = body?.options;
  if (rawOptions === undefined || rawOptions === null) return {};

  if (typeof rawOptions !== 'object' || Array.isArray(rawOptions)) {
    throw new Error('Invalid options (must be an object)');
  }

  const allowedKeys = new Set(['timeout', 'printLayout']);
  const unsupportedKeys = Object.keys(rawOptions).filter((key) => !allowedKeys.has(key));
  if (unsupportedKeys.length > 0) {
    throw new Error(`Unsupported PDF options: ${unsupportedKeys.join(', ')}`);
  }

  const parsed: { timeout?: number; printLayout?: PrintLayoutOptions } = {};
  if (rawOptions.timeout !== undefined) {
    const timeout =
      typeof rawOptions.timeout === 'number' ? rawOptions.timeout : Number(rawOptions.timeout);
    if (!Number.isInteger(timeout) || timeout < 1000 || timeout > MAX_PDF_TIMEOUT_MS) {
      throw new Error(`Invalid options.timeout (must be an integer between 1000 and ${MAX_PDF_TIMEOUT_MS})`);
    }
    parsed.timeout = timeout;
  }
  if (rawOptions.printLayout !== undefined) {
    validatePrintLayoutOptions(rawOptions.printLayout);
    parsed.printLayout = rawOptions.printLayout;
  }

  return parsed;
}

function parseDisplayOrder(body: any): number {
  const value = body?.displayOrder;
  const asNumber = typeof value === 'number' ? value : Number(value);
  if (!Number.isInteger(asNumber) || asNumber <= 0) {
    throw new Error('Invalid displayOrder (must be integer >= 1)');
  }
  return asNumber;
}

function ensureLegacyImagesNotProvided(body: any): string | null {
  if (body?.images === undefined) return null;
  return 'Top-level "images" is no longer supported. Put image objects inside data section rows.';
}

function parseSheetSelector(body: any):
  | { sheetId: number; sheetName?: undefined }
  | { sheetName: string; sheetId?: undefined }
  | null {
  const sheetSelectBy = body?.sheetSelectBy as SheetSelectBy | undefined;
  const sheetSelectValue = body?.sheetSelectValue as unknown;

  // デフォルト: どちらも揃っていない場合は未指定扱い
  if (!sheetSelectBy || sheetSelectValue === undefined || sheetSelectValue === null) return null;

  if (sheetSelectBy === 'id') {
    const asNumber = typeof sheetSelectValue === 'number' ? sheetSelectValue : Number(sheetSelectValue);
    if (!Number.isInteger(asNumber) || asNumber <= 0) {
      throw new Error('Invalid sheetSelectValue for sheetSelectBy="id" (must be integer >= 1)');
    }
    return { sheetId: asNumber };
  }

  if (sheetSelectBy === 'name') {
    if (typeof sheetSelectValue !== 'string' || sheetSelectValue.trim() === '') {
      throw new Error('Invalid sheetSelectValue for sheetSelectBy="name" (must be non-empty string)');
    }
    return { sheetName: sheetSelectValue };
  }

  throw new Error('Invalid sheetSelectBy (must be "id" or "name")');
}

// ===== Health Check Endpoint =====
app.get('/health', (req: Request, res: Response) => {
  res.json({
    status: 'ok',
    timestamp: new Date().toISOString(),
    service: 'Nodenberg API Server',
    version: '0.0.1',
  });
});

// Detailed operational information is authenticated by the global API key middleware.
app.get('/status', (req: Request, res: Response) => {
  const pdfConversion = getPdfConversionHealth();
  res.json({
    status: pdfConversion.nodeMemory.acceptingPdfConversions && pdfConversion.runtimeSafe
      ? 'ok'
      : 'degraded',
    timestamp: new Date().toISOString(),
    service: 'Nodenberg API Server',
    version: '0.0.1',
    apiRequests: apiRequestLimiter.getStats(),
    pdfRequests: pdfRequestLimiter.getStats(),
    pdfConversion,
  });
});

// ===== Template Management Endpoints =====

/**
 * POST /template/placeholders
 * Detect placeholders in Excel template
 */
app.post('/template/placeholders', async (req: Request, res: Response) => {
  try {
    const { templateBase64, detailed } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    const generator = new ExcelGenerator();

    if (detailed) {
      const placeholderInfo = await generator.getPlaceholderInfo(templateBase64);
      return res.json({
        success: true,
        placeholders: placeholderInfo,
      });
    } else {
      const placeholders = await generator.findPlaceholders(templateBase64);
      return res.json({
        success: true,
        placeholders,
      });
    }
  } catch (error) {
    handleError(res, error, 'Failed to find placeholders');
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

/**
 * POST /template/info
 * Get template information (sheet count, dimensions, etc.)
 */
app.post('/template/info', async (req: Request, res: Response) => {
  try {
    const { templateBase64 } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    const generator = new ExcelGenerator();
    const templateInfo = await generator.getTemplateInfo(templateBase64);

    return res.json({
      success: true,
      templateInfo,
      note: 'Print settings are automatically preserved by direct XML editing.',
    });
  } catch (error) {
    handleError(res, error, 'Failed to get template info');
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

/**
 * POST /template/sheets
 * Get sheet list with display order and sheetId
 */
app.post('/template/sheets', async (req: Request, res: Response) => {
  try {
    const { templateBase64 } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    const generator = new ExcelGenerator();
    const sheets = await generator.getTemplateSheets(templateBase64);

    return res.json({
      success: true,
      sheetCount: sheets.length,
      sheets,
    });
  } catch (error) {
    handleError(res, error, 'Failed to get sheet list');
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

async function handleTemplateValidate(req: Request, res: Response) {
  try {
    const { templateId, templateName, base64Data, generateJsonTemplate } = req.body;

    if (!templateId || !templateName || !base64Data) {
      return res.status(400).json({
        error: 'Template ID, name, and base64 data are required',
      });
    }

    const manager = new ExcelTemplateManager();
    const template = await manager.uploadTemplate(
      templateId,
      templateName,
      base64Data,
      generateJsonTemplate || false
    );

    return res.json({
      success: true,
      template: {
        id: template.id,
        name: template.name,
        uploadedAt: template.uploadedAt,
        hasJsonTemplate: !!template.jsonTemplate,
      },
    });
  } catch (error) {
    handleError(res, error, 'Failed to validate template');
  } finally {
    res.locals.apiRequestRelease?.();
  }
}

/**
 * POST /template/validate
 * Validate template payload and optionally generate JSON template
 */
app.post('/template/validate', handleTemplateValidate);

/**
 * POST /template/upload (deprecated alias)
 * Backward-compatible alias of /template/validate
 */
app.post('/template/upload', (req: Request, res: Response) => {
  res.setHeader('Deprecation', 'true');
  res.setHeader('Sunset', '2026-12-31');
  return handleTemplateValidate(req, res);
});

// ===== Document Generation Endpoints =====

/**
 * POST /generate/excel
 * Generate Excel file from template with placeholder replacement
 */
app.post('/generate/excel', async (req: Request, res: Response) => {
  try {
    const { templateBase64, data } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    if (!data) {
      return res.status(400).json({ error: 'Placeholder data is required' });
    }

    const legacyImagesError = ensureLegacyImagesNotProvided(req.body);
    if (legacyImagesError) {
      return res.status(400).json({ error: legacyImagesError });
    }

    let requestOptions: { printLayout?: PrintLayoutOptions };
    try {
      requestOptions = parsePrintLayoutRequestOptions(req.body);
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid options',
        details: e instanceof Error ? e.message : String(e),
      });
    }

    const generator = new ExcelGenerator();
    let excelBuffer: Buffer;
    try {
      const selector = parseSheetSelector(req.body);
      excelBuffer = await generator.generateExcel(templateBase64, data, {
        ...(selector || {}),
        ...requestOptions,
      });
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid sheet selector',
        details: e instanceof Error ? e.message : String(e),
      });
    }

    // Convert Buffer to base64
    const base64Result = excelBuffer.toString('base64');

    return res.json({
      success: true,
      data: base64Result,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  } catch (error) {
    handleError(res, error, 'Failed to generate Excel');
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

/**
 * POST /generate/excel/by-display-order
 * Generate Excel file by selecting a sheet via display order (1-based)
 */
app.post('/generate/excel/by-display-order', async (req: Request, res: Response) => {
  try {
    const { templateBase64, data } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    if (!data) {
      return res.status(400).json({ error: 'Placeholder data is required' });
    }

    const legacyImagesError = ensureLegacyImagesNotProvided(req.body);
    if (legacyImagesError) {
      return res.status(400).json({ error: legacyImagesError });
    }

    let requestOptions: { printLayout?: PrintLayoutOptions };
    try {
      requestOptions = parsePrintLayoutRequestOptions(req.body);
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid options',
        details: e instanceof Error ? e.message : String(e),
      });
    }

    const generator = new ExcelGenerator();
    let excelBuffer: Buffer;
    try {
      const displayOrder = parseDisplayOrder(req.body);
      const sheets = await generator.getTemplateSheets(templateBase64);
      const selectedSheet = sheets.find((s) => s.displayOrder === displayOrder);
      if (!selectedSheet) {
        return res.status(400).json({
          error: 'Invalid displayOrder',
          details: `displayOrder=${displayOrder} is out of range (1..${sheets.length})`,
        });
      }

      excelBuffer = await generator.generateExcel(templateBase64, data, {
        sheetName: selectedSheet.name,
        ...requestOptions,
      });
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid displayOrder',
        details: e instanceof Error ? e.message : String(e),
      });
    }

    const base64Result = excelBuffer.toString('base64');

    return res.json({
      success: true,
      data: base64Result,
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  } catch (error) {
    handleError(res, error, 'Failed to generate Excel');
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

/**
 * POST /generate/pdf
 * Generate PDF file from Excel template (requires LibreOffice)
 */
app.post('/generate/pdf', async (req: Request, res: Response) => {
  res.locals.pdfWorkStarted = true;
  try {
    const { templateBase64, data } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    if (!data) {
      return res.status(400).json({ error: 'Placeholder data is required' });
    }

    const legacyImagesError = ensureLegacyImagesNotProvided(req.body);
    if (legacyImagesError) {
      return res.status(400).json({ error: legacyImagesError });
    }

    let pdfRequestOptions: { timeout?: number; printLayout?: PrintLayoutOptions };
    try {
      pdfRequestOptions = parsePdfRequestOptions(req.body);
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid options',
        details: e instanceof Error ? e.message : String(e),
      });
    }
    const { printLayout, ...sofficeOptions } = pdfRequestOptions;
    const generator = new PDFGenerator(sofficeOptions);

    // Check if LibreOffice is installed
    const isInstalled = await generator.checkLibreOfficeInstalled();
    if (!isInstalled) {
      return res.status(503).json({
        error: 'LibreOffice is not installed',
        details: 'PDF generation requires LibreOffice. Please install it from https://www.libreoffice.org/download/download/',
        installInstructions: {
          windows: 'Download and install from https://www.libreoffice.org/download/download/',
          macOS: 'Run: brew install --cask libreoffice',
          linux: 'Run: sudo apt-get install libreoffice',
        },
      });
    }

    let selector: ReturnType<typeof parseSheetSelector>;
    try {
      selector = parseSheetSelector(req.body);
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid sheet selector',
        details: e instanceof Error ? e.message : String(e),
      });
    }
    const pdfOptions = { ...sofficeOptions, ...(selector || {}), printLayout };
    const pdfBuffer = await generator.generatePDF(templateBase64, data, pdfOptions);

    // Convert Buffer to base64
    const base64Result = pdfBuffer.toString('base64');

    return res.json({
      success: true,
      data: base64Result,
      mimeType: 'application/pdf',
    });
  } catch (error) {
    handleError(res, error, 'Failed to generate PDF');
  } finally {
    res.locals.pdfRequestRelease?.();
    res.locals.apiRequestRelease?.();
  }
});

/**
 * POST /generate/pdf/by-display-order
 * Generate PDF by selecting a sheet via display order (1-based)
 */
app.post('/generate/pdf/by-display-order', async (req: Request, res: Response) => {
  res.locals.pdfWorkStarted = true;
  try {
    const { templateBase64, data } = req.body;

    if (!templateBase64) {
      return res.status(400).json({ error: 'Template base64 data is required' });
    }

    if (!data) {
      return res.status(400).json({ error: 'Placeholder data is required' });
    }

    const legacyImagesError = ensureLegacyImagesNotProvided(req.body);
    if (legacyImagesError) {
      return res.status(400).json({ error: legacyImagesError });
    }

    let pdfRequestOptions: { timeout?: number; printLayout?: PrintLayoutOptions };
    try {
      pdfRequestOptions = parsePdfRequestOptions(req.body);
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid options',
        details: e instanceof Error ? e.message : String(e),
      });
    }
    const { printLayout, ...sofficeOptions } = pdfRequestOptions;
    const generator = new PDFGenerator(sofficeOptions);

    const isInstalled = await generator.checkLibreOfficeInstalled();
    if (!isInstalled) {
      return res.status(503).json({
        error: 'LibreOffice is not installed',
        details: 'PDF generation requires LibreOffice. Please install it from https://www.libreoffice.org/download/download/',
        installInstructions: {
          windows: 'Download and install from https://www.libreoffice.org/download/download/',
          macOS: 'Run: brew install --cask libreoffice',
          linux: 'Run: sudo apt-get install libreoffice',
        },
      });
    }

    let selectedSheetName: string;
    try {
      const displayOrder = parseDisplayOrder(req.body);
      const excelGenerator = new ExcelGenerator();
      const sheets = await excelGenerator.getTemplateSheets(templateBase64);
      const selectedSheet = sheets.find((s) => s.displayOrder === displayOrder);
      if (!selectedSheet) {
        return res.status(400).json({
          error: 'Invalid displayOrder',
          details: `displayOrder=${displayOrder} is out of range (1..${sheets.length})`,
        });
      }
      selectedSheetName = selectedSheet.name;
    } catch (e) {
      return res.status(400).json({
        error: 'Invalid displayOrder',
        details: e instanceof Error ? e.message : String(e),
      });
    }
    const pdfOptions = { ...sofficeOptions, sheetName: selectedSheetName, printLayout };
    const pdfBuffer = await generator.generatePDF(templateBase64, data, pdfOptions);

    const base64Result = pdfBuffer.toString('base64');

    return res.json({
      success: true,
      data: base64Result,
      mimeType: 'application/pdf',
    });
  } catch (error) {
    handleError(res, error, 'Failed to generate PDF');
  } finally {
    res.locals.pdfRequestRelease?.();
    res.locals.apiRequestRelease?.();
  }
});

// JSON parser and unexpected middleware errors must not fall through to Express's HTML error page.
app.use((error: unknown, req: Request, res: Response, next: NextFunction) => {
  if (res.headersSent) return next(error);
  const parserError = error as Error & { status?: number; type?: string };
  try {
    if (parserError.type === 'entity.too.large' || parserError.status === 413) {
      return res.status(413).json({
        error: 'Request body is too large',
        code: 'REQUEST_BODY_LIMIT_EXCEEDED',
      });
    }
    if (parserError instanceof SyntaxError && parserError.status === 400) {
      return res.status(400).json({ error: 'Invalid JSON body' });
    }
    console.error('Unhandled request error:', error);
    return res.status(500).json({ error: 'Internal Server Error' });
  } finally {
    res.locals.pdfRequestRelease?.();
    res.locals.apiRequestRelease?.();
  }
});

// ===== 404 Handler =====
app.use((req: Request, res: Response) => {
  try {
    res.status(404).json({
      error: 'Not Found',
      message: `Endpoint ${req.method} ${req.path} does not exist`,
    });
  } finally {
    res.locals.apiRequestRelease?.();
  }
});

// ===== Start Server =====
const server = app.listen(port, () => {
  console.log('╔══════════════════════════════════════════════════════════════╗');
  console.log('║                                                              ║');
  console.log('║   Nodenberg API Server                                       ║');
  console.log('║   Excel & PDF Generation with XML-based print preservation   ║');
  console.log('║                                                              ║');
  console.log('╚══════════════════════════════════════════════════════════════╝');
  console.log('');
  console.log(`✓ Server running on: http://localhost:${port}`);
  console.log(`✓ Health check:      http://localhost:${port}/health`);
  console.log(`✓ API Authentication: ${API_KEY ? '🔒 Enabled' : '🔓 Disabled'}`);
  console.log('');
  console.log('Available Endpoints:');
  console.log('  • GET  /health');
  console.log('  • GET  /status');
  console.log('  • POST /template/placeholders');
  console.log('  • POST /template/info');
  console.log('  • POST /template/sheets');
  console.log('  • POST /template/validate');
  console.log('  • POST /template/upload');
  console.log('  • POST /generate/excel');
  console.log('  • POST /generate/excel/by-display-order');
  console.log('  • POST /generate/pdf');
  console.log('  • POST /generate/pdf/by-display-order');
  console.log('');
  console.log('Press Ctrl+C to stop');
  console.log('');
});
server.requestTimeout = HTTP_REQUEST_TIMEOUT_MS;
server.headersTimeout = HTTP_HEADERS_TIMEOUT_MS;
server.setTimeout(HTTP_SOCKET_TIMEOUT_MS);

// ===== Graceful Shutdown =====
async function shutdown(signal: 'SIGTERM' | 'SIGINT' | 'PDF_CLEANUP_UNSAFE'): Promise<void> {
  if (shuttingDown) return;
  shuttingDown = true;
  console.log(`${signal} received, shutting down gracefully...`);

  const serverClosed = new Promise<void>((resolve, reject) => {
    server.close((error) => error ? reject(error) : resolve());
  });
  const deadline = new Promise<never>((_, reject) => {
    setTimeout(() => reject(new Error('Graceful shutdown timed out')), 10_000).unref();
  });

  try {
    await Promise.race([
      Promise.all([shutdownSofficeProcesses(), serverClosed]),
      deadline,
    ]);
    process.exit(0);
  } catch (error) {
    console.error('Graceful shutdown failed:', error);
    process.exit(1);
  }
}

process.once('SIGTERM', () => void shutdown('SIGTERM'));
process.once('SIGINT', () => void shutdown('SIGINT'));
