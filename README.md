# DocFlow — Client-Side PDF & Word Converter

A clean, minimalist, iOS-inspired web app that converts **PDF to Word (`.docx`)** and **Word (`.docx`) to PDF** entirely in your browser. No server uploads, no accounts, and no software installation required.

## Deploying to GitHub Pages
1. Create a new public repository on GitHub (e.g. `docflow`).
2. Upload `index.html`, `style.css`, `script.js`, and `README.md`.
3. Go to **Settings → Pages**.
4. Under **Source**, select **Deploy from a branch** → choose `main` and `/ (root)` → click **Save**.
5. Your site will be live at `https://<your-username>.github.io/docflow/`.

## Libraries Used (via CDN)
- **PDF.js** — Reads and renders PDF pages.
- **docx** — Generates valid Microsoft Word (`.docx`) documents in the browser.
- **Mammoth.js** — Converts `.docx` files to semantic HTML with tables and embedded images.
- **html2pdf.js** — Renders HTML into downloadable PDF documents.