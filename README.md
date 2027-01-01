# FX Journal — Free Offline Mobile Forex Trading Journal (PWA)

A free, fast, offline-first **Forex Trading Journal** built as a mobile-friendly Progressive Web App (PWA).

## Key Features
- **100% Free & Offline-First**: Runs entirely on your device using IndexedDB + Service Worker cache. No paid servers or subscriptions.
- **Zero Data Loss When Changing Phones**:
  1. **1-Tap JSON Full Backup & Restore**: Download a backup file (includes all trades, settings, and chart screenshots) and save it to Google Drive, Telegram, or Email. Restore it on any new phone in seconds.
  2. **Free Google Sheets Cloud Sync**: Paste the included [google-apps-script.js](./google-apps-script.js) into your own free Google Sheet to automatically back up and restore your trades across devices.
  3. **CSV Export**: Export your entire trade log to Excel or Google Sheets anytime.
- **Forex-Focused Trade Logging**: Currency pair quick chips, Buy/Sell, Lot Size, Entry/SL/TP/Exit, auto-calculated **Pips** and **Risk:Reward (R:R)**, Session, Strategy, Emotion, Notes, and compressed Chart Screenshots.
- **Analytics & Equity Curve**: Net P&L, Current Balance, Win Rate %, Profit Factor, Avg R:R, Max Drawdown %, interactive SVG Equity Curve, and breakdowns by Pair, Session, Strategy, and Emotion.
- **Bilingual (`বাংলা` / `EN`) & Dark/Light Theme**.

## Free Setup on GitHub Pages (Mobile App Install)
1. Push this folder to a GitHub repository.
2. Go to **Settings → Pages → Deploy from a branch** → select `main` and `/` (root).
3. Open the `https://<username>.github.io/<repo>/` URL in **Chrome (Android)** or **Safari (iPhone)**.
4. Tap **Install / Add to Home Screen** — it now works offline like a native mobile app!
