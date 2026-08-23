# Nodenberg API Documentation

Pure Express API Server for Excel & PDF generation.

- Standard placeholders are replaced by editing `xl/sharedStrings.xml` directly.
- Table expansion supports both legacy `{{#array.field}}` and section-table `{{##section.table.cell}}`.
- Section-table mode detects the target sheet automatically, expands multi-row record blocks, and recalculates `Print_Area`.
- For PDF generation through LibreOffice, page breaks are aligned to the template page settings and record boundaries.

## Base URL

Local (dev):
```
http://localhost:3000
```

Docker (compose default):
```
http://localhost:3200
```

---

## Authentication

API key authentication is **required** for all endpoints except `/health`.

### Setup

1. Create a `.env` file in the project root (copy from `.env.example`)
2. Set the `API_KEY` environment variable:
   ```bash
   API_KEY=change-me
   ```
3. Restart the server

**Generate a secure API key:**
```bash
# Using openssl
openssl rand -hex 32

# Or use a strong password generator
```

### Usage

Include the API key in the `X-API-Key` header for all requests:

```bash
curl -H "X-API-Key: change-me" \
  http://localhost:3000/template/placeholders
```

**Important:**
- API key is **required** for all endpoints except `/health`
- If `API_KEY` is not configured, the server will return a 500 error
- Keep your API key secret and never commit it to version control
- Use different keys for development and production

**Browser clients (CORS):**
- Preflight `OPTIONS` requests are allowed without API key.
- Actual API requests still require `X-API-Key` (except `/health`).

### Error Responses

**Unauthorized (401)** - Invalid or missing API key:
```json
{
  "error": "Unauthorized",
  "message": "Valid API key required. Provide it in the X-API-Key header."
}
```

**Server Error (500)** - API key not configured on server:
```json
{
  "error": "Server Configuration Error",
  "message": "API_KEY is not configured on the server. Please set API_KEY in .env file."
}
```

**Request Body Too Large (413)** - JSON body exceeds the configured endpoint limit:
```json
{
  "error": "Request body is too large",
  "code": "REQUEST_BODY_LIMIT_EXCEEDED"
}
```

**Resource Limit Exceeded (503)** - Server capacity or resource guard rejected work:
```json
{
  "error": "Resource limit exceeded",
  "code": "RESOURCE_LIMIT_EXCEEDED",
  "message": "Server resource limits rejected the request. Retry later or contact the server administrator."
}
```

`RESOURCE_LIMIT_EXCEEDED` is intentionally broad. Clients can distinguish it
from authentication and payload-size failures, but the exact limiter is kept in
server logs and authenticated `GET /status` so operators can tune the deployment
without exposing internal capacity details.

---

## Endpoints

### 1. Health Check

Check server status.

**Endpoint:** `GET /health`

**Request:**
```bash
curl http://localhost:3000/health
```

**Response:**
```json
{
  "status": "ok",
  "timestamp": "2025-12-13T07:30:00.000Z",
  "service": "Nodenberg API Server",
  "version": "0.0.1"
}
```

The unauthenticated health response contains only static service health
information. Detailed runtime information is available from the authenticated
status endpoint.

#### Operational Status

**Endpoint:** `GET /status`

**Authentication:** `X-API-Key` required

```bash
curl -H "X-API-Key: YOUR_API_KEY" http://localhost:3000/status
```

The response includes non-PDF POST and PDF request/conversion queue usage, Node.js RSS,
managed LibreOffice process count, conversion counters, Linux thread count,
and cgroup PID usage. Requests without a valid API key return `401`. Use this
endpoint with server logs to diagnose `RESOURCE_LIMIT_EXCEEDED` responses.

---

### 2. Detect Placeholders

Detect placeholders in Excel template.

**Endpoint:** `POST /template/placeholders`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg...",
  "detailed": false
}
```

**Parameters:**
- `templateBase64` (required): Base64-encoded Excel file
- `detailed` (optional): Return detailed placeholder information (default: false)

**Simple Response (detailed: false):**
```json
{
  "success": true,
  "placeholders": ["会社名", "請求日", "支払期限", "#明細.番号", "#明細.項目"]
}
```

**Detailed Response (detailed: true):**
```json
{
  "success": true,
  "placeholders": [
    {
      "placeholder": "{{会社名}}",
      "key": "会社名",
      "count": 2
    },
    {
      "placeholder": "{{#明細.番号}}",
      "key": "#明細.番号",
      "count": 9
    }
  ]
}
```

**Example:**
```bash
curl -X POST http://localhost:3000/template/placeholders \
  -H "Content-Type: application/json" \
  -H "X-API-Key: your-api-key-here" \
  -d '{
    "templateBase64": "UEsDBBQABg...",
    "detailed": true
  }'
```

*Note: Omit the `X-API-Key` header if authentication is not enabled.*

---

### 3. Get Template Info

Get template metadata (sheets, cells, etc.).

**Endpoint:** `POST /template/info`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg..."
}
```

**Response:**
```json
{
  "success": true,
  "templateInfo": {
    "sheetCount": 2,
    "sheets": [
      {
        "id": 1,
        "name": "Sheet1",
        "rowCount": 0,
        "columnCount": 0
      },
      {
        "id": 2,
        "name": "Sheet2",
        "rowCount": 0,
        "columnCount": 0
      }
    ]
  }
}
```

**Example:**
```bash
curl -X POST http://localhost:3000/template/info \
  -H "Content-Type: application/json" \
  -d '{
    "templateBase64": "UEsDBBQABg..."
  }'
```

---

### 4. Get Sheet List

Get sheet list with display order, `sheetId`, and sheet name.

**Endpoint:** `POST /template/sheets`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg..."
}
```

**Response:**
```json
{
  "success": true,
  "sheetCount": 3,
  "sheets": [
    {
      "displayOrder": 1,
      "id": 1,
      "name": "スタンダード請求書 単位あり 10％"
    },
    {
      "displayOrder": 2,
      "id": 2,
      "name": "スタンダード請求書 単位あり 10％ _2"
    },
    {
      "displayOrder": 3,
      "id": 3,
      "name": "参照シート"
    }
  ]
}
```

**Example:**
```bash
curl -X POST http://localhost:3000/template/sheets \
  -H "Content-Type: application/json" \
  -d '{
    "templateBase64": "UEsDBBQABg..."
  }'
```

---

### 5. Validate Template

Validate template payload and optionally generate JSON template.

**Endpoint:** `POST /template/validate`

**Request Body:**
```json
{
  "templateId": "invoice-v1",
  "templateName": "請求書テンプレート",
  "base64Data": "UEsDBBQABg...",
  "generateJsonTemplate": true
}
```

**Parameters:**
- `templateId` (required): Template identifier (string)
- `templateName` (required): Human-readable name (string)
- `base64Data` (required): Base64-encoded Excel file
- `generateJsonTemplate` (optional): Generate a JSON template by reading the workbook via ExcelJS (default: false)

**Response:**
```json
{
  "success": true,
  "template": {
    "id": "invoice-v1",
    "name": "請求書テンプレート",
    "uploadedAt": "2025-12-14T11:00:00.000Z",
    "hasJsonTemplate": true
  }
}
```

**Example:**
```bash
curl -X POST http://localhost:3000/template/validate \
  -H "Content-Type: application/json" \
  -d '{
    "templateId": "invoice-v1",
    "templateName": "請求書テンプレート",
    "base64Data": "UEsDBBQABg...",
    "generateJsonTemplate": true
  }'
```

**Compatibility note:**
- `POST /template/upload` is kept as a backward-compatible alias and is deprecated.

---

### 6. Generate Excel

Generate Excel file by replacing placeholders with data.

**Endpoint:** `POST /generate/excel`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg...",
  "data": {
    "担当者": "山田太郎",
    "会社名": "テスト株式会社",
    "請求": {
      "明細": [
        {
          "番号": 1,
          "項目": "Webデザイン一式",
          "数量": 15,
          "単位": "個",
          "単価": 8000,
          "image": {
            "contentType": "image/png",
            "base64": "iVBORw0KGgoAAA..."
          }
        }
      ]
    }
  }
}
```

**Parameters:**
- `templateBase64` (required): Base64-encoded Excel template
- `data` (required): Object with placeholder replacements
- `sheetSelectBy` (optional): `"id"` or `"name"` (only effective when `sheetSelectValue` is also provided)
- `sheetSelectValue` (optional): Sheet selector value (integer for `"id"`, string for `"name"`)

**Response:**
```json
{
  "success": true,
  "data": "UEsDBBQABg..."
}
```

**Response Fields:**
- `data`: Base64-encoded generated Excel file

**Example:**
```bash
curl -X POST http://localhost:3000/generate/excel \
  -H "Content-Type: application/json" \
  -d '{
    "templateBase64": "UEsDBBQABg...",
    "data": {
      "会社名": "テスト株式会社",
      "日付": "2025/12/13",
      "金額": "¥1,234,567",
      "担当者": "山田太郎",
      "請求": {
        "明細": [
          {
            "image": {
              "contentType": "image/png",
              "base64": "iVBORw0KGgoAAA..."
            }
          }
        ]
      }
    },
    "sheetSelectBy": "name",
    "sheetSelectValue": "スタンダード請求書 単位あり 10％ "
  }' \
  --output response.json

# Extract and decode the file
cat response.json | jq -r '.data' | base64 -d > output.xlsx
```

**Important Notes:**
- Standard placeholders are replaced by editing `xl/sharedStrings.xml`
- If the template uses array placeholders like `{{#明細.項目}}` (legacy), the server may also:
  - Insert rows into `xl/worksheets/sheet1.xml` to fit array data
  - Update `xl/workbook.xml` `_xlnm.Print_Area` when rows overflow
- If the template uses section-table placeholders like `{{##請求.明細.項目}}` (recommended), the server:
  - Detects the target sheet dynamically (not fixed to `sheet1.xml`)
  - Treats the contiguous rows containing the same `section.table` placeholders as one record block
  - Duplicates the whole block per record and preserves style/merge-cells
  - Treats `{ base64, contentType }` objects in section rows as images for the matching `{{##section.table.imageField}}` cells
  - Fits section images inside the target cell or merged range with aspect ratio preserved and a 2px inner padding
  - Inserts blank rows before a record when the record would cross a printed page
  - Rebuilds `_xlnm.Print_Area` for the target sheet from page settings and generated row layout
- If an image would cross a print-page boundary, it is moved to the next page as one block
- `{{#...}}` and `{{##...}}` cannot be mixed in the same template

---

### 7. Generate Excel (By Display Order)

Generate Excel by selecting one sheet using display order (1-based).

**Endpoint:** `POST /generate/excel/by-display-order`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg...",
  "data": {
    "会社名": "テスト株式会社",
    "日付": "2025/12/13",
    "金額": "¥1,234,567",
    "担当者": "山田太郎"
  },
  "displayOrder": 1
}
```

**Parameters:**
- `templateBase64` (required): Base64-encoded Excel template
- `data` (required): Object with placeholder replacements
- `displayOrder` (required): 1-based sheet display order

**Example:**
```bash
curl -X POST http://localhost:3000/generate/excel/by-display-order \
  -H "Content-Type: application/json" \
  -H "X-API-Key: your-api-key-here" \
  -d '{
    "templateBase64": "UEsDBBQABg...",
    "data": {
      "会社名": "テスト株式会社",
      "日付": "2025/12/13",
      "金額": "¥1,234,567",
      "担当者": "山田太郎"
    },
    "displayOrder": 1
  }'
```

---

### 8. Generate PDF

Generate PDF file from Excel template (requires LibreOffice).

**Endpoint:** `POST /generate/pdf`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg...",
  "data": {
    "会社名": "テスト株式会社",
    "日付": "2025/12/13",
    "金額": "¥1,234,567",
    "担当者": "山田太郎",
    "請求": {
      "明細": [
        {
          "image": {
            "contentType": "image/png",
            "base64": "iVBORw0KGgoAAA..."
          }
        }
      ]
    }
  }
}
```

**Parameters:**
- `templateBase64` (required): Base64-encoded Excel template
- `data` (required): Object with placeholder replacements
- `sheetSelectBy` (optional): `"id"` or `"name"` (only effective when `sheetSelectValue` is also provided)
- `sheetSelectValue` (optional): Sheet selector value (integer for `"id"`, string for `"name"`)
- `options` (optional): PDF generation options. Currently only `timeout` is accepted.

**Response:**
```json
{
  "success": true,
  "data": "JVBERi0xLjQKJeLjz9..."
}
```

**Response Fields:**
- `data`: Base64-encoded generated PDF file

**Example:**
```bash
curl -X POST http://localhost:3000/generate/pdf \
  -H "Content-Type: application/json" \
  -d '{
    "templateBase64": "UEsDBBQABg...",
    "data": {
      "会社名": "テスト株式会社",
      "日付": "2025/12/13",
      "金額": "¥1,234,567",
      "担当者": "山田太郎"
    },
    "sheetSelectBy": "id",
    "sheetSelectValue": 1
  }' \
  --output response.json

# Extract and decode the file
cat response.json | jq -r '.data' | base64 -d > output.pdf
```

---

### 9. Generate PDF (By Display Order)

Generate PDF by selecting one sheet using display order (1-based).

**Endpoint:** `POST /generate/pdf/by-display-order`

**Request Body:**
```json
{
  "templateBase64": "UEsDBBQABg...",
  "data": {
    "会社名": "テスト株式会社",
    "日付": "2025/12/13",
    "金額": "¥1,234,567",
    "担当者": "山田太郎"
  },
  "displayOrder": 1,
  "options": {
    "timeout": 30000
  }
}
```

**Parameters:**
- `templateBase64` (required): Base64-encoded Excel template
- `data` (required): Object with placeholder replacements
- `displayOrder` (required): 1-based sheet display order
- `options` (optional): PDF generation options. Currently only `timeout` is accepted.

**Example:**
```bash
curl -X POST http://localhost:3000/generate/pdf/by-display-order \
  -H "Content-Type: application/json" \
  -H "X-API-Key: your-api-key-here" \
  -d '{
    "templateBase64": "UEsDBBQABg...",
    "data": {
      "会社名": "テスト株式会社",
      "日付": "2025/12/13",
      "金額": "¥1,234,567",
      "担当者": "山田太郎"
    },
    "displayOrder": 1
  }'
```

**Requirements:**
- LibreOffice must be installed on the server
- Uses `soffice` command-line tool
- First request may be slower due to LibreOffice initialization

**Error Response (LibreOffice not installed):**
```json
{
  "error": "LibreOffice is required for PDF generation but is not installed",
  "details": "Please install LibreOffice: sudo apt-get install libreoffice"
}
```

---

## Error Responses

All endpoints return errors in the following format:

```json
{
  "error": "Error message",
  "details": "Detailed error description"
}
```

**Common HTTP Status Codes:**
- `200` - Success
- `400` - Bad Request (missing required parameters)
- `500` - Internal Server Error
- `503` - Service Unavailable (LibreOffice not installed)

---

## File Encoding

All file data is transmitted as **Base64-encoded strings**.

### Encoding a file (example in Node.js):
```javascript
const fs = require('fs');
const fileBuffer = fs.readFileSync('template.xlsx');
const templateBase64 = fileBuffer.toString('base64');
```

### Decoding a response (example in Node.js):
```javascript
const outputBuffer = Buffer.from(response.data, 'base64');
fs.writeFileSync('output.xlsx', outputBuffer);
```

### Encoding a file (example in Python):
```python
import base64

with open('template.xlsx', 'rb') as f:
    template_base64 = base64.b64encode(f.read()).decode('utf-8')
```

### Decoding a response (example in Python):
```python
import base64

output_data = base64.b64decode(response['data'])
with open('output.xlsx', 'wb') as f:
    f.write(output_data)
```

---

## Placeholder Format

Placeholders in Excel templates should use the following format:

```
{{placeholder_name}}
```

### Array (Table) placeholders

For table expansion, use:
```
{{#ArrayName.field}}
```

Example:
- `{{#明細.番号}}`
- `{{#明細.項目}}`
- `{{#明細.数量}}`
- `{{#明細.単位}}`
- `{{#明細.単価}}`

### Section + Table placeholders (multi-row block)

For multi-row record expansion, use:
```
{{##section.table.cell}}
```

Example:
- `{{##請求.明細.番号}}`
- `{{##請求.明細.項目}}`
- `{{##請求.明細.数量}}`
- `{{##請求.明細.単価}}`
- `{{##請求.明細.image}}`

JSON mapping (v1 endpoint compatible):
```json
{
  "data": {
    "請求": {
      "明細": [
        {
          "番号": 1,
          "項目": "Webデザイン",
          "数量": 2,
          "単価": 8000,
          "image": {
            "base64": "iVBORw0KGgoAAA...",
            "contentType": "image/png"
          }
        },
        { "番号": 2, "項目": "バナー制作", "数量": 5, "単価": 6000 }
      ]
    }
  }
}
```

Rules:
- Same `section` cannot appear in multiple blocks in one template (error)
- Rows for one `section.table` block must be contiguous
- If data is shorter than template block count, remaining template block cells are cleared

**Examples:**
- `{{会社名}}`
- `{{date}}`
- `{{total_amount}}`
- `{{customer_name}}`

**Important:**
- Placeholders are case-sensitive
- Can contain Japanese characters, letters, numbers, and underscores
- Must be wrapped in double curly braces `{{ }}`
- `#` is for array rows, `##` is for section/table rows

---

## XML-Based Generation

The current implementation preserves Excel print settings by editing the XML files inside `.xlsx` directly.

### How it works:

1. **Direct XML Manipulation**
   - Unzips Excel file (XLSX is a ZIP archive)
   - Directly edits `xl/sharedStrings.xml`
   - Replaces placeholder text in the XML
   - Re-zips the file

2. **Why this approach is used:**
   - **100% preservation** of print settings
   - Headers, footers, margins, page breaks all maintained
   - No library limitations (ExcelJS, xlsx, etc. lose settings)

3. **Implementation:**
   - Located in: `src/lib/placeholderReplacer.ts`
   - Uses: JSZip for ZIP manipulation
   - Pattern: `{{placeholder}}` detection via regex

---

## Multi-page Print Area

If the template defines `_xlnm.Print_Area` in `xl/workbook.xml`, the server recalculates it after row expansion.

- The first print-area range defines the base column range and the starting page position.
- For section-table output, page boundaries are determined from the template page settings, row heights, and record boundaries.
- When a record must move to the next page, blank rows are inserted before that record.
- Those blank rows are kept in the previous page's `Print_Area` so the generated Excel file still looks natural when opened in Excel or LibreOffice.

For section image cells:
- Image objects in `section.table[]` are anchored to the matching placeholder cell or merged range
- Images are scaled to fit within the target area with aspect ratio preserved and a 2px inner padding
- If an image would cross a print-page boundary, its drawing anchor is moved to the next page
- This prevents a single image from being split between page 1 and page 2 in the exported PDF
- Legacy image placeholders such as `{{%image}}` are not supported. Use section
  placeholders such as `{{##section.table.image}}` and put `{ base64,
  contentType }` image objects in the matching section row.

### Print Layout Options

Print layout must be shared by Excel and PDF generation. PDF endpoints should
not accept independent margin or paper settings. Both Excel and PDF generation
accept the same `options.printLayout` object, apply it to the XLSX before
section expansion and pagination, and then convert that same XLSX to PDF when
needed.

Request shape:

```json
{
  "templateBase64": "...",
  "data": {},
  "options": {
    "printLayout": {
      "marginPreset": "narrow",
      "margins": {
        "top": 0,
        "bottom": 0,
        "header": 0,
        "footer": 0
      },
      "fit": {
        "width": 1,
        "height": 0
      },
      "recalculatePagination": true
    }
  }
}
```

Endpoint behavior:

- `POST /generate/excel` returns the XLSX after `printLayout`, placeholder
  replacement, section expansion, `Print_Area`, and `rowBreaks` are applied.
- `POST /generate/excel/by-display-order` accepts the same `printLayout` object
  while selecting the output sheet by display order.
- `POST /generate/pdf` runs the same XLSX generation path and converts the
  resulting XLSX to PDF. Layout-related PDF-only options are intentionally not
  supported.
- `POST /generate/pdf/by-display-order` also runs the same XLSX generation path
  while selecting the output sheet by display order.
- A future `POST /generate/bundle` endpoint may return both XLSX and PDF from
  one generated XLSX so callers can verify both outputs came from the same
  layout.

Validation rules:

- Omitted `printLayout` preserves the template print settings.
- `marginPreset` supports `normal`, `narrow`, and `wide`.
- `margins` is a partial inch-based override with keys `left`, `right`, `top`,
  `bottom`, `header`, and `footer`.
- When both `marginPreset` and `margins` are supplied, apply the preset first
  and then override the supplied fields.
- `margins: {}` and unsupported keys return 400.
- `recalculatePagination` may be omitted or set to `true`.
- `recalculatePagination: false` returns 400. Disabling recalculation is not
  supported because print layout changes require `Print_Area` and `rowBreaks`
  to be rebuilt from the updated worksheet settings.

---

## Testing

### CLI Test Suite

Run the basic API check script:
```bash
npm test
```

This script verifies:
- Health check
- Placeholder detection (simple)
- Placeholder detection (detailed)
- Template info
- Excel generation
- PDF generation

### GUI Test Client

This project does not ship a Next.js UI.

Use the separate static test client in `04_api-test-client` (served by `http-server`).

**Features:**
- File upload
- JSON image object input for `{{##section.table.image}}`
- Placeholder detection
- Template info display
- JSON data input
- Excel/PDF generation
- File download

---

## Development

### Start development server (hot-reload):
```bash
npm run dev
```

### Build for production:
```bash
npm run build
```

### Start production server:
```bash
npm start
```

### Initialize LibreOffice (for PDF generation):
```bash
npm run init-libreoffice
```

---

## Operational Limits

Authenticated POST requests are bounded by startup environment variables before
JSON parsing. PDF generation has additional LibreOffice-specific controls for
conversion concurrency, queue depth, request size, output size, timeout, and RSS
admission. See [ENVIRONMENT.md](ENVIRONMENT.md) for the full reference and
tuning examples.

Client-visible operational failures are grouped deliberately:

- `413 REQUEST_BODY_LIMIT_EXCEEDED` means the request body exceeds the configured endpoint limit.
- `503 RESOURCE_LIMIT_EXCEEDED` means server capacity or resource controls rejected the request.

The API does not expose which individual resource control was hit. Server
administrators should inspect logs for `Resource limit rejected request` and use
`GET /status` for queue, memory, process, thread, and cgroup PID signals.

---

## CORS

Browser access is denied cross-origin by default. Set `CORS_ALLOWED_ORIGINS` to
a comma-separated allowlist such as `https://app.example.com`. Server-to-server
requests without an `Origin` header are unaffected. Preflight `OPTIONS` requests
are allowed without API key, but actual API requests still require `X-API-Key`
except for `/health`.

---

## Support

For issues or questions:
- GitHub: https://github.com/nodenberg/nodenberg
- Documentation: This file (API.md)

---

## Version

**Current Version:** 0.0.1

**Last Updated:** 2026-03-08
