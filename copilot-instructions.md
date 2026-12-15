# Copilot instructions for this repository

- Project: free warehouse "items out" log. Mobile page `index.html` (GitHub Pages, vanilla HTML/JS, no build step, no frameworks) posts to a Google Apps Script web app (`Code.gs`) that appends rows to a Google Sheet. Read README.md first.
- UI language is Hebrew, RTL (`dir="rtl"`). All user-facing text must be in Hebrew.
- Keep `index.html` a single self-contained file. External libs only via CDN (`html5-qrcode`, `tesseract.js`).
- Requests to Apps Script must stay `POST` with `Content-Type: text/plain;charset=utf-8` (avoids CORS preflight). Do not add custom headers.
- Never change `API_URL`/`API_KEY` or the sheet/column names unless explicitly asked; if you change the request/response shape, update both `index.html` and `Code.gs` and say that `Code.gs` must be pasted manually into Apps Script and redeployed as a new version.
- Preserve offline queue (localStorage `wh_pending`), duplicate protection by record `id`, and the result dialog (ok / warn / err).
- Part-number pattern lives in `PART_PATTERNS`; add new formats there.
- The target users are warehouse workers on phones: big buttons, minimal typing, clear success/failure feedback.
- Do not commit secrets or personal data.
