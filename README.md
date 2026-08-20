# Nodenberg - Excel Report Generator

Node.js-based Excel report generation system with print settings preservation.

- Standard placeholders are replaced by editing `xl/sharedStrings.xml` directly, which preserves template print settings.
- Table expansion supports `{{#array.field}}` and `{{##section.table.cell}}`, including image objects inside section rows.
- Section-table mode detects the target sheet automatically, duplicates multi-row record blocks, and recalculates `Print_Area` for Excel/PDF output.
- `options.printLayout` applies the same print layout to generated Excel and PDF output.
- If an image would cross a print-page boundary, it is moved to the next page as one block.

## Features

- 🎯 **Print Settings Preservation** - keeps template print settings; for table expansion, updates target `sheetX.xml` + `workbook.xml` as needed
- 🧾 **Shared Excel/PDF Print Layout** - optional `options.printLayout` updates XLSX print settings before pagination and PDF conversion
- 🖼️ **Image Embedding** - supports image objects such as `{ base64, contentType }` in `section.table[]` rows, fitted inside the target cell/range with a 2px inner padding
- ⚡ **Fast Processing** - Direct XML manipulation (~50-100ms per document)
- 🔒 **Secure** - W3C-compliant XML escaping prevents injection attacks
- 🐳 **Docker Ready** - Includes LibreOffice and Japanese fonts
- 🌐 **REST API** - Easy integration with existing systems
- 🧪 **Test Client** - Separate static client in `04_api-test-client`

## Quick Start

### Using Docker Compose (Recommended)

```bash
# 1. Clone the repository
git clone https://github.com/nodenberg/nodenberg.git
cd nodenberg

# 2. Create .env file
cp .env.example .env

# 3. Generate secure API key
echo "API_KEY=$(openssl rand -base64 32)" >> .env

# 4. Start with Docker Compose
docker compose up -d

# 5. Check status
docker compose ps
```

The application will be available at `http://localhost:3200`.

**詳細なDockerの使用方法は [docs/DOCKER.md](docs/DOCKER.md) を参照してください。**

### Manual Docker Setup

```bash
# Build the image
docker build -t nodenberg-api .

# Run the container
docker run -d \
  -p 3200:3100 \
  -e API_KEY=your-secret-api-key \
  -e PORT=3100 \
  --name nodenberg-api \
  nodenberg-api
```

### Local Development

```bash
# Install dependencies
npm install

# Start development server
npm run dev
```

## API Endpoints

### Express API (default: Port 3000 / Docker: Port 3200)

- **GET  /health** - Health check (no API key required)
- **GET  /status** - Detailed operational status (API key required)
- **POST /template/placeholders** - Detect placeholders in template
- **POST /template/info** - Get template information
- **POST /template/validate** - Validate template metadata (optional JSON template generation)
- **POST /generate/excel** - Generate Excel file (supports table expansion)
- **POST /generate/pdf** - Generate PDF file (requires LibreOffice)

### PDF/LibreOffice resource protection

PDF conversion starts a dedicated headless LibreOffice process for each request.
Each conversion receives a private `UserInstallation` profile, so concurrent
requests do not share a LibreOffice profile. The process is started without a
shell, is subject to the request timeout, and its process group (including
descendants) is terminated on timeout or abnormal termination. After every
conversion the server emits a structured `soffice.process.observation` log and,
on Linux, includes `/proc/self/task` and cgroup `pids.current`/`pids.max`
measurements. A remaining process is cleaned up; if cleanup cannot be confirmed,
the conversion fails explicitly and the API process exits so the Docker restart
policy can restore a clean process namespace.

Authenticated POST requests are bounded before JSON parsing. PDF conversion has
an additional, stricter LibreOffice limit. Set these environment variables to tune them:

| Variable | Default | Description |
| --- | ---: | --- |
| `API_MAX_CONCURRENCY` | `2` | Maximum non-PDF authenticated POST requests processed simultaneously |
| `API_MAX_QUEUE` | `4` | Maximum waiting non-PDF POST requests; overflow returns HTTP `503` |
| `API_MAX_RSS_MB` | `768` | Reject new non-PDF POST work at or above this Node.js RSS value |
| `API_MAX_REQUEST_MB` | `20` | Maximum JSON body size for non-PDF endpoints |
| `HTTP_REQUEST_TIMEOUT_MS` | `30000` | Maximum time to receive and complete an HTTP request |
| `HTTP_HEADERS_TIMEOUT_MS` | `15000` | Maximum time to receive HTTP headers |
| `HTTP_SOCKET_TIMEOUT_MS` | `70000` | Socket idle timeout; must exceed the PDF timeout by at least 5 seconds |
| `PDF_MAX_CONCURRENCY` | `1` | Maximum simultaneous LibreOffice conversions |
| `PDF_MAX_QUEUE` | `2` | Maximum waiting conversions; overflow returns HTTP `503` with code `PDF_CONVERSION_CAPACITY_EXCEEDED` |
| `PDF_MAX_RSS_MB` | `640` | Reject new conversions at or above this Node.js RSS value with HTTP `503` |
| `PDF_MAX_REQUEST_MB` | `20` | Maximum JSON body size for PDF endpoints |
| `PDF_MAX_OUTPUT_MB` | `32` | Maximum generated PDF size before Base64 encoding |
| `PDF_MAX_TIMEOUT_MS` | `60000` | Maximum request-selectable LibreOffice timeout |

Invalid values are configuration errors; they are not silently replaced. The
LibreOffice installation/version probe is cached briefly so each request does
not spawn an extra `--version` process.

Browser access is denied cross-origin by default. Set `CORS_ALLOWED_ORIGINS` to
a comma-separated allowlist such as `https://app.example.com`. Server-to-server
requests without an `Origin` header are unaffected.

Docker Compose also applies runtime defenses. Defaults are `2g` memory,
`256` PIDs, `512MB` V8 old-space, and `init: true`. The container runs as the
unprivileged `node` user with a read-only root filesystem, dropped capabilities,
a bounded `/tmp`, and bounded JSON logs.

`PDF_MAX_RSS_MB` is an admission-control safeguard for the Node.js process. It
does not include LibreOffice child-process memory. The Docker memory limit is
the hard limit for Node.js and LibreOffice together. `GET /status` reports the
queue, managed LibreOffice process count, cleanup counters, Node.js RSS, Linux thread
count, and cgroup PID usage.

The production cleanup guarantee targets the supplied Linux Docker container.
Windows development runs use `taskkill /T`, but Windows cannot reliably discover
a detached descendant after its launcher has already exited without a native Job
Object helper. Do not use the bare Windows process mode for production workloads.

### Print Layout Options

`POST /generate/excel`, `POST /generate/excel/by-display-order`,
`POST /generate/pdf`, and `POST /generate/pdf/by-display-order` accept the
same `options.printLayout` object. PDF generation does not apply independent
PDF-only margins; it generates the same print-layout-adjusted XLSX first, then
converts that XLSX to PDF.

Example:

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
      "paperSize": "A4",
      "orientation": "portrait",
      "recalculatePagination": true
    }
  }
}
```

Supported margin presets are `normal`, `narrow`, and `wide`. `margins` is a
partial inch-based override for `left`, `right`, `top`, `bottom`, `header`, and
`footer`. `recalculatePagination` may be omitted or set to `true`; `false` is
rejected because print layout changes require `Print_Area` and `rowBreaks` to
be rebuilt from the updated worksheet settings.

See [docs/API.md](docs/API.md) and [docs/EXCELs.md](docs/EXCELs.md) for the
full XML-level behavior.

See [docs/API.md](docs/API.md) for request/response examples.

Placeholder formats:
- `{{会社名}}` - normal text
- `{{#明細.項目}}` - legacy array row
- `{{##請求.明細.項目}}` - section/table multi-row detail block
- `{{##請求.明細.image}}` - section/table image cell

### Build for Production

```bash
npm run build

# Start production server
npm start
```

## Troubleshooting

### LibreOffice conversion smoke test

The Docker image build runs a headless conversion and fails when LibreOffice is
not usable. In a bare local development environment, run the same smoke test
manually:

```bash
# Verify a headless LibreOffice conversion
npm run init-libreoffice

# Then start development server
npm run dev
```

Each API conversion uses a new private LibreOffice profile. Runtime startup does
not execute the smoke-test command. This
prevents a timed-out initialization process from surviving while the long-running
API server starts.

### Code Changes Not Reflected

If code changes are not reflected:

```bash
# Rebuild TypeScript output
npm run build
```

### Build Errors Not Resolving

If build errors persist even after fixing the code:

```bash
# Clean build artifacts and reinstall
rm -rf node_modules dist
npm install
npm run build
```

### Development vs Production Differences

If the app behaves differently in development (`npm run dev`) vs production (`npm start`):

```bash
# Test with production build locally
npm run build
npm start
```

### Available Commands

| Command | Description |
|---------|-------------|
| `npm run dev` | Start development server (with cache) |
| `npm run build` | Build TypeScript to `dist/` |
| `npm start` | Start the built server without an unmanaged LibreOffice init process |
| `npm run init-libreoffice` | Run a headless LibreOffice conversion smoke test |

## Architecture

### Shared-String Based Generation

This application generates Excel files by editing the XML inside `.xlsx` files directly:

1. **Reads Excel as ZIP**: .xlsx files are ZIP archives containing XML files
2. **Edits `sharedStrings.xml` directly**: Placeholders are stored in `xl/sharedStrings.xml`
3. **Preserves print settings**:
   - For normal placeholders: worksheet XML is not modified
   - For table expansion:
     - Legacy `{{#...}}`: `sheet1.xml` and `workbook.xml` may be updated
     - Section-table `{{##section.table.cell}}`: target worksheet XML and `workbook.xml` may be updated
     - Section-table output recalculates page boundaries from print settings and record layout before rebuilding `Print_Area`
   - When `options.printLayout` is specified, `pageMargins`, `pageSetup`, and
     fit-to-page settings are applied to worksheet XML before pagination so
     Excel and PDF output share the same layout source.
4. **XML escaping**: All user input is automatically escaped using W3C-compliant XML escaping

### Section-table Placeholder Example

Template placeholder:

```text
{{##請求.明細.項目}}
```

Section image placeholder:

```text
{{##請求.明細.image}}
```

Request data (`POST /generate/excel`, same v1 endpoint):

```json
{
  "data": {
    "会社名": "テスト株式会社",
    "請求": {
      "明細": [
        { "番号": 1, "項目": "Webデザイン一式", "数量": 2, "単価": 8000 },
        {
          "番号": 2,
          "項目": "バナー制作",
          "数量": 5,
          "単価": 6000,
          "image": {
            "base64": "iVBORw0KGgoAAA...",
            "contentType": "image/png"
          }
        }
      ]
    }
  }
}
```

**Benefits**:
- ✅ Print settings are kept from the template
- ✅ Fast processing (~50-100ms)
- ✅ Secure (automatic XML escaping)
- ✅ No manual validation required

**Comparison**:

| Method | Print Settings | Speed | Security |
|--------|---------------|-------|----------|
| ExcelJS | ❌ Changes values | Medium | ✅ |
| xlsx-populate | ✅ Preserves | Medium | ✅ |
| Direct XML (manual escaping) | ✅ Preserves | Fast | ⚠️ Manual escaping required |
| **Direct XML (current implementation)** | ✅ Preserves | Fast | ✅ Auto-escaping |

### Section-Table Paging

For `{{##section.table.cell}}`, the server treats the contiguous template rows for one record as one block.

- Rows are duplicated per record while preserving cell style, merged cells, and formulas.
- Section images are scaled with aspect ratio preserved and placed inside the target cell/range with a 2px inner padding on each side.
- Page layout is expressed the same way Excel does for manual printing: a single `Print_Area` range plus manual row breaks (`<rowBreaks>`), so the page break preview shows one print range with page-break lines inside it.
- When a record would cross a page, a manual row break is placed before that record so it starts on the next page. No blank padding rows are inserted.
- `Print_Area` keeps the template's column range and start row, and its end row is extended by the number of inserted rows.

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Repository

- **GitHub**: [https://github.com/nodenberg/nodenberg](https://github.com/nodenberg/nodenberg)
- **Issues**: [https://github.com/nodenberg/nodenberg/issues](https://github.com/nodenberg/nodenberg/issues)

## Acknowledgments

- Built with Express + TypeScript
- Uses [JSZip](https://stuk.github.io/jszip/) for Excel file manipulation
- PDF generation powered by [LibreOffice](https://www.libreoffice.org/)
