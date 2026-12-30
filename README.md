# FormaKit

[![Deploy](https://github.com/sanjaysubedi2063-sketch/mega-website/actions/workflows/deploy-pages.yml/badge.svg)](https://github.com/sanjaysubedi2063-sketch/mega-website/actions/workflows/deploy-pages.yml)

Convert Word documents to PDF, merge photos and resize images in the browser. No account, no watermark, and files stay on your device by default.

**Live site: [sanjaysubedi.com.np](https://sanjaysubedi.com.np)**

![FormaKit home page showing the Word to PDF, Image Merger and Image Resizer tools](docs/screenshot-home.jpg)

## Built with

- **Frontend:** Next.js 15, React 19, TypeScript, Tailwind CSS 4
- **Document engine:** JSZip, pdfmake and pdf.js, running in the browser
- **Optional backend:** Python, FastAPI, LibreOffice and PyMuPDF
- **Delivery:** GitHub Actions runs lint, type checks and tests, then deploys to GitHub Pages

## Tools & Privacy Model

| Tool | Execution Mode | Network Upload |
| --- | --- | --- |
| **Image Merger** (`/tools/image-merge/`) | 100% client-side HTML5 Canvas | None |
| **Image Resizer** (`/tools/image-resizer/`) | 100% client-side HTML5 Canvas | None |
| **Word to PDF** (`/tools/word-to-pdf/`) — **Offline Browser Draft** *(default)* | 100% client-side OOXML + `pdfmake` + `pdfjs-dist` | None |
| **Word to PDF** (`/tools/word-to-pdf/`) — **Server / Local LibreOffice** *(opt-in)* | Uploads `.docx` to explicitly configured `NEXT_PUBLIC_CONVERTER_API_URL` | Only when configured & explicitly selected |

- **Zero silent uploads:** `wordToPdfEngine()` never guesses `http://<host>:8000` and never uploads files unless `NEXT_PUBLIC_CONVERTER_API_URL` is set (HTTPS on HTTPS pages, or `localhost`/`127.0.0.1` for local dev) and the user selects **Server / Local LibreOffice (High Fidelity)**.
- **Offline draft coverage:** Keeps Word page size and orientation, styles, numbered lists, tab stops, tables (merged cells, borders, table styles, repeated header rows), headers/footers with page numbers, footnotes at the bottom of the page, columns, text wrapped around pictures, text boxes, shapes, charts, equations, watermarks, EMF/WMF/TIFF pictures, links, PDF bookmarks, emoji and Nepali (Devanagari) text that can be copied and searched.
- **Offline draft limits:** Fonts that are not bundled are replaced by a look-alike, so line breaks can differ. Vertical East Asian text and warped WordArt are drawn as ordinary text. Text typed in old Nepali fonts (Preeti, Kantipur) must be converted to Unicode first. Password-protected and old `.doc` files are refused with a message. The page shows a notice when a picture, chart or font could not be used.

## Local Frontend Development

Requirements: Node.js 22+ and npm.

```bash
npm ci
npm run dev
```

Open `http://localhost:3000`.

### Frontend Verification Commands

```bash
npm run lint         # UTF-8/BOM/mojibake checks + static security/hygiene checks
npm run typecheck    # tsc --noEmit
npm test             # Frontend unit tests (magic bytes, UrlPool, server client, sanitize)
npm run build        # Static export into ./out (output: 'export', trailingSlash: true)
npm run test:export  # Verifies ./out/.nojekyll, routes, worker, canonicals
```

## Optional High-Fidelity Backend (Local or Self-Hosted)

The FastAPI backend in `converter-backend/` converts `.docx`/`.doc` files through an isolated LibreOffice (`soffice`) profile and validates every generated PDF with PyMuPDF (`%PDF-` header + non-empty page count).

### Prerequisites

1. **Python 3.11+**
2. **LibreOffice** (`soffice` on `PATH` or configured via `SOFFICE_PATH`)

### Local Setup (Windows PowerShell)

```powershell
cd converter-backend
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
uvicorn main:app --host 127.0.0.1 --port 8000
```

### Connecting the Frontend

Create `.env.local` in the repo root (or pass the variable at build time for a self-hosted static deployment):

```env
NEXT_PUBLIC_CONVERTER_API_URL=http://127.0.0.1:8000
```

For production HTTPS deployments (such as `https://sanjaysubedi.com.np`), point `NEXT_PUBLIC_CONVERTER_API_URL` to an **HTTPS** reverse proxy (e.g., Nginx, Caddy, or Cloudflare Tunnel) in front of `uvicorn`:

```env
NEXT_PUBLIC_CONVERTER_API_URL=https://convert.sanjaysubedi.com.np
```

### Backend Environment Variables

| Variable | Default | Description |
| --- | --- | --- |
| `ALLOWED_ORIGINS` | `https://sanjaysubedi.com.np,https://www.sanjaysubedi.com.np,http://localhost:3000,http://127.0.0.1:3000` | Comma-separated explicit CORS allowlist (wildcard `*` is rejected) |
| `MAX_UPLOAD_MB` | `30` | Strict streaming upload cap in MB (returns HTTP `413` on excess) |
| `MAX_CONCURRENT_CONVERSIONS` | `2` | Bounded `asyncio.Semaphore` limit for parallel LibreOffice jobs |
| `CONVERSION_QUEUE_TIMEOUT_SEC` | `30` | Max wait seconds before returning HTTP `503` when busy |
| `SOFFICE_PATH` | auto-detected | Explicit path to `soffice` binary |

### Backend Tests

```bash
python -m unittest discover -s converter-backend/tests -v
```

## How the Offline Draft Works

All files are in `lib/engines/`. A document goes through three steps:

1. **Read:** `docx-reader.ts` turns the Word file into paragraphs, tables and pictures. It uses `docx-model.ts` (styles, numbering), `docx-shapes.ts` and `docx-geometry.ts` (shapes, text boxes), `docx-chart.ts`, `docx-math.ts`, `docx-images.ts` and `docx-metafile.ts` (EMF/WMF/TIFF).
2. **Lay out:** `docx-layout.ts` breaks lines and pages by Word's rules.
3. **Draw:** `docx-draw.ts` writes the PDF.

`docx-pdfmake-fallback.ts` runs the steps and checks the file first. `docx-types.ts` holds the shared types. Layout rules are tested in `tests/docx-draft.test.ts`.

## Fonts in Offline Draft Mode

`public/fonts/docx/` holds free fonts with the same letter widths as common Word fonts (Calibri, Cambria, Arial, Times New Roman, Courier New), plus Noto Sans Devanagari for Nepali and DejaVu Sans for symbols. The browser downloads only the ones a document needs. Licences are in `public/fonts/docx/LICENSES.txt`.

To add another font, use `registerPdfMakeCustomFont()` or `loadCustomFontFromUrl()` from `lib/engines/docx-fonts.ts`.

## Author

Built by [Sanjay Subedi](https://github.com/sanjaysubedi2063-sketch), Kathmandu, Nepal.
