# The Smith Cellar

A wine journal and home-cellar app, made for Brett.

- **The app** (this folder) is hosted on GitHub Pages and can be added to a phone's home screen.
- **The data** lives in Brett's own Google Sheet ("The Smith Cellar"), with full-size photos in his Google Drive. Nothing personal is stored in this repository.
- **The connection** is the Apps Script in `apps-script/Code.gs`, deployed from the Sheet as a web app. It only answers requests that carry the cellar passcode (Script property `APP_PASSCODE`).

## Settings

Edit `config.js`:

- `SMITH_API`: the web app address from Apps Script (ends in `/exec`). Empty means the app runs with sample wines.
- `SMITH_DEDICATION`: the line on the welcome screen and About page.

## Updating

`index.html` here is built from the main app file by `build-site.py`, which adds the home-screen icon, offline support and `config.js`. `apps-script/index.html` is the same app for running directly from Apps Script.
