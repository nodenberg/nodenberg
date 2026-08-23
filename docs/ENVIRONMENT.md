# Environment Variables

Nodenberg reads environment variables at process startup. Invalid numeric values
fail fast instead of falling back silently. Restart the server or container after
changing these settings.

Docker Compose reads `.env` from the project root. `API_KEY` is required for all
API endpoints except `GET /health`.

## Required And Basic Settings

| Variable | Default | Range | Description |
| --- | ---: | --- | --- |
| `API_KEY` | none | string | API authentication key. Compose fails fast when it is missing. |
| `PORT` | `3000` (`3200` in Docker docs) | valid port | HTTP listen port. |
| `NODE_ENV` | unset (`production` in Docker) | string | Runtime environment. Production suppresses internal error details. |
| `CORS_ALLOWED_ORIGINS` | empty | comma-separated origins | Browser origin allowlist. Requests without an `Origin` header are unaffected. |

## API Request Admission

These settings protect authenticated non-PDF `POST` endpoints before JSON body
parsing.

| Variable | Default | Range | Description |
| --- | ---: | --- | --- |
| `API_MAX_CONCURRENCY` | `2` | `1`-`64` | Maximum simultaneous non-PDF authenticated POST requests. |
| `API_MAX_QUEUE` | `4` | `0`-`1024` | Maximum waiting non-PDF POST requests. Overflow returns `503 RESOURCE_LIMIT_EXCEEDED`. |
| `API_MAX_RSS_MB` | `768` | `64`-`1048576` | Reject new non-PDF POST work at or above this Node.js RSS value. |
| `API_MAX_REQUEST_MB` | `20` | `1`-`100` | JSON body size limit for non-PDF endpoints. Overflow returns `413 REQUEST_BODY_LIMIT_EXCEEDED`. |

## PDF And LibreOffice Admission

PDF generation launches headless LibreOffice with a private profile per
conversion. These settings bound conversion admission and output handling.

| Variable | Default | Range | Description |
| --- | ---: | --- | --- |
| `PDF_MAX_CONCURRENCY` | `1` | `1`-`16` | Maximum simultaneous LibreOffice conversions. Increase this only with enough container memory and PID headroom. |
| `PDF_MAX_QUEUE` | `2` | `0`-`1024` | Maximum waiting PDF conversions. Overflow returns `503 RESOURCE_LIMIT_EXCEEDED`. |
| `PDF_MAX_RSS_MB` | `640` | `64`-`1048576` | Reject new PDF conversions at or above this Node.js RSS value. This does not include LibreOffice child-process memory. |
| `PDF_MAX_REQUEST_MB` | `20` | `1`-`100` | JSON body size limit for PDF endpoints. Overflow returns `413 REQUEST_BODY_LIMIT_EXCEEDED`. |
| `PDF_MAX_OUTPUT_MB` | `32` | `1`-`1024` | Maximum generated PDF size before Base64 encoding. Overflow returns `503 RESOURCE_LIMIT_EXCEEDED`. |
| `PDF_MAX_TIMEOUT_MS` | `60000` | `1000`-`300000` | Maximum request-selectable LibreOffice timeout. |

## HTTP Timeouts

| Variable | Default | Range | Description |
| --- | ---: | --- | --- |
| `HTTP_REQUEST_TIMEOUT_MS` | `30000` | `1000`-`300000` | Maximum time to receive and complete an HTTP request. |
| `HTTP_HEADERS_TIMEOUT_MS` | `15000` | `1000`-`300000` | Maximum time to receive HTTP headers. Must be less than or equal to `HTTP_REQUEST_TIMEOUT_MS`. |
| `HTTP_SOCKET_TIMEOUT_MS` | `70000` | `1000`-`600000` | Socket idle timeout. Must be at least `PDF_MAX_TIMEOUT_MS + 5000`. |

## Docker Runtime Controls

These Compose variables protect Node.js and LibreOffice together at the container
level.

| Variable | Default | Description |
| --- | ---: | --- |
| `NODENBERG_MEM_LIMIT` | `2g` | Compose service memory limit. This is the hard limit for Node.js and LibreOffice combined. |
| `NODENBERG_PIDS_LIMIT` | `256` | Compose service PID limit. Increase this when raising PDF concurrency. |
| `NODENBERG_INIT` | `true` | Enables the Compose init process for child reaping. |
| `NODENBERG_NODE_MAX_OLD_SPACE_MB` | `512` | V8 old-space limit inside the container. |

The container also runs as the unprivileged `node` user with a read-only root
filesystem, dropped capabilities, bounded `/tmp`, and bounded JSON logs.

## Client-Visible Failure Classes

Clients can distinguish resource tuning/capacity failures from authentication
and payload-size failures without receiving internal limiter details.

| HTTP status | Code | Meaning |
| ---: | --- | --- |
| `401` | none | Missing or invalid `X-API-Key`. |
| `413` | `REQUEST_BODY_LIMIT_EXCEEDED` | Request body exceeds the configured endpoint body limit. |
| `503` | `RESOURCE_LIMIT_EXCEEDED` | Server resource controls rejected the request. Retry later or contact the server administrator. |

The API intentionally does not expose whether the exact cause was queue depth,
RSS admission, output size, cleanup safety, or another PDF resource guard. Server
administrators should inspect logs for `Resource limit rejected request` and use
authenticated `GET /status` for queue, managed LibreOffice process, cleanup,
Node.js RSS, Linux thread, and cgroup PID signals.

## Tuning Examples

Allow two simultaneous PDF conversions with more queue and container headroom:

```bash
PDF_MAX_CONCURRENCY=2
PDF_MAX_QUEUE=4
NODENBERG_MEM_LIMIT=3g
NODENBERG_PIDS_LIMIT=384
```

Tighten API request admission for a small container:

```bash
API_MAX_CONCURRENCY=1
API_MAX_QUEUE=2
API_MAX_RSS_MB=512
API_MAX_REQUEST_MB=10
```

If clients report `503 RESOURCE_LIMIT_EXCEEDED`, first check server logs and
`GET /status`. Raise only the setting that matches the observed bottleneck, and
keep Docker memory/PID limits aligned with any increase in PDF concurrency.
