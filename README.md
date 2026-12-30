# Docx → CMS HTML Converter

Client-side converter that turns exported Google Docs (`.docx`) into clean CMS-ready HTML and image `.zip` assets directly in the browser.

## Modes
- **News (`index.html`)**: Standard article conversion with styled tables, summary boxes, FAQs, callout links, and image extraction.
- **Silo (`silo.html`)**: Wraps content in `cdcms_*` sections, assigns numeric heading IDs, and generates a linked Table of Contents.

## Project Structure
- `index.html` — News converter page
- `silo.html` — Silo converter page
- `styles.css` — Shared UI and live preview styles
- `src/zip.js` — Lightweight ZIP reader/writer
- `src/docxParser.js` — `.docx` XML & image parser/resizer
- `src/htmlConverter.js` — HTML & CMS formatting engine
- `src/app.js` — UI controller
- `.nojekyll` — Disables Jekyll on GitHub Pages for direct static serving

## Hosting on GitHub Pages
1. Push `index.html`, `silo.html`, `styles.css`, `src/`, `.nojekyll`, `.gitignore`, and `README.md` to a GitHub repository.
2. Open **Settings → Pages** in the repository.
3. Under **Build and deployment**, set **Source** to **Deploy from a branch**, select **`main`** and **`/ (root)`**, then click **Save**.
4. Your site will be live at `https://<your-username>.github.io/<repo-name>/` (and `https://<your-username>.github.io/<repo-name>/silo.html`).
