# Recurring Entries Review

A browser-based monthly review for a recurring entries schedule and a GL account list. The Python review engine runs in WebAssembly in the browser. Vercel serves static files. Workbook contents and result ZIPs stay in the browser.

## Deploy with GitHub and Vercel

1. Push the files in this directory to the root of a GitHub repository. Keep accounting exports and result ZIPs out of the repository.
2. In Vercel, open **Add New → Project** and import the GitHub repository.
3. Set the project root to the directory containing `package.json`. The preset is **Other**, the build command is `npm run build`, and the output directory is `dist`. The included configuration sets these values. No environment variables are needed.
4. Deploy and use the deployment URL Vercel returns. Subsequent pushes to the configured production branch trigger a new deployment.

For a local build, use Node.js 24, run `npm ci` and `npm run build`, and serve the `dist` directory over HTTP (for example, `python -m http.server --directory dist 8000`).

## Usage

Upload the Recurring Entries Schedule and GL Account List, then choose the posting month. The app uses the built-in blank ResMan import layout. It generates one worksheet per property and separate upload files by property and posting date. Red-font entries and explicit DO NOT ENTER rows are excluded. A row needs a posting date in the selected month and a supported debit and credit pair. When the selected month has no schedule, the app automatically uses the latest earlier dated schedule in the workbook. The export identifies that source and dates drafts in the selected month, preserving month-end dates. Confirm the source amounts and expiry before importing. Explicit Debit Account and Credit Account columns can supply the pair for other recurring entries. Review ambiguous accounts, comments, period expiry and existing ResMan postings before importing.

## Dependencies

The build bundles Pyodide from the pinned npm package and the pinned openpyxl and et_xmlfile wheels in `vendor/`. The wheels include their license notices. Pyodide is distributed under MPL-2.0 and its corresponding source is available from [Pyodide v0.29.5](https://github.com/pyodide/pyodide/tree/0.29.5). Browser runtime assets are served from the same deployment.
