# Macro Log

Lightweight, zero-build static PWA for AI photo calorie and macro tracking, built for lean-bulk progress tracking and iPhone Home Screen use. Matches the structure and design system of Barbell Log.

## How it works

- **Live app:** Served via GitHub Pages from the repository root (`index.html`). Pushing edits to `main` runs `.github/workflows/pages.yml` and updates the live app automatically.
- **Sync and AI photo analysis:** Meals, weigh-ins, favorites, and goals are cached in `localStorage` and synced to Google Sheets through `apps-script/Code.gs` (`MacroLogState`, `Meals`, and `Weights` tabs). That same locked Apps Script endpoint calls Gemini (`gemini-4-hydrogen`) server-side using your `GEMINI_API_KEY` stored in Apps Script Script Properties so no API keys live in this repository.
- **Device setup:** Paste your Apps Script Web App URL (including `?key=...`) once in **Goals & settings -> Google Sheets & AI sync URL** on each device. It stays in `localStorage` only. An optional device-only Gemini API key field is also available if you want direct photo analysis before setting up Google Sheets.
- **Install on iPhone:** Open the live GitHub Pages URL in Safari, tap Share, and choose **Add to Home Screen**.
