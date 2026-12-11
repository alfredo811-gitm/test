# SheetShift — JSON to Excel Converter

SheetShift turns JSON into a downloadable Excel workbook (`.xlsx`). It runs entirely in your browser: no account, backend, or file upload to a server is required.

## Use the converter

1. Open the deployed site or run the app locally using the instructions below.
2. Select **Upload file**, then drag a `.json` file onto the drop area or click **Browse files**. Alternatively, select **Paste JSON** and paste your data.
3. Check the row and column counts and the preview. The preview shows up to four rows and eight columns; the download includes all rows and columns.
4. Click **Download Excel**. Open the resulting `.xlsx` file in Excel or another spreadsheet app that supports the format.

Click **Try sample data** to test the converter without providing your own file. Uploaded files keep their original base name (for example, `scores.json` becomes `scores.xlsx`); pasted data downloads as `converted.xlsx`.

## JSON viewer

After uploading a file or pasting valid JSON, use the buttons in the viewer to switch between five views:

| Mode | What it shows |
| --- | --- |
| Code | A formatted JSON sample. |
| Tree | Expandable nested objects and arrays. |
| Table | A spreadsheet-style preview of up to four rows and eight columns. |
| Grid | The same tabular sample organized into one card per row. |
| Graph | A node-and-branch view of the sample’s JSON structure. |

The viewer limits the sample size, nesting, and text length to stay responsive. Switching modes does not change the data exported to Excel.

## Example

```json
[
  { "name": "Ada", "score": 98, "active": true },
  { "name": "Grace", "score": 96, "team": "Research" }
]
```

The workbook contains one sheet named **Data**:

| name | score | active | team |
| --- | ---: | --- | --- |
| Ada | 98 | TRUE | |
| Grace | 96 | | Research |

### How JSON maps to Excel

- Each entry in a top-level array becomes a row. A single object becomes one row.
- Object keys become column headers. If later objects introduce new keys, they get additional columns.
- A top-level scalar or a non-object entry in an array goes into a `value` column. Nested objects and arrays are stored as JSON text, not flattened into separate columns.
- Missing fields and `null` values become blank cells. Numbers and booleans are exported as their respective Excel types. Strings that look like formulas remain text.
- Use JSON strings for long IDs and numbers that must retain every digit. JSON numbers are subject to JavaScript and Excel precision limits.

## Installation guide: run locally

1. Install [Git](https://git-scm.com/downloads) and [Node.js 22](https://nodejs.org/) (npm is included with Node.js).
2. In a terminal, verify the tools with `git --version`, `node --version`, and `npm --version`.
3. Clone the project, install its dependencies, and start the local server:

```sh
git clone https://github.com/alfredo811-gitm/test.git
cd test
git switch arena/0eb3883f-test  # Only needed until PR #1 is merged into main
npm ci
npm run dev
```

4. Open the URL printed by Vite (normally `http://localhost:5173`). Run `npm test` for the automated conversion tests and `npm run build` to generate the production site in `dist/`. Serve that directory with a static web server rather than opening `index.html` directly from disk.

## Deploy to GitHub Pages

1. Open the repository on GitHub and go to **Settings → Pages**. You need permission to change repository settings.
2. Under **Build and deployment**, set **Source** to **GitHub Actions**.
3. Merge the app into `main`. The included **Deploy to GitHub Pages** workflow runs tests, builds the site, and publishes `dist/` on pushes to `main`. Once the workflow is on `main`, you can also run it manually from **Actions**.
4. Check the workflow run for the deployment result. The published URL appears under **Settings → Pages** after a successful deployment.

You can also deploy `dist/` to another static host. No environment variables or backend are required.

## Large files

File uploads accept up to **600 MiB** (629,145,600 bytes), including files above 500 MB. Use the file picker or drag and drop for large inputs instead of pasting. The app processes files in a background worker and reads large top-level arrays in chunks. Conversion still depends on available browser memory and Excel worksheet limits. If the browser runs out of memory or Excel cannot fit the result, split the JSON into smaller arrays and convert each separately.

## Troubleshooting

| Problem | What to do |
| --- | --- |
| Invalid JSON | Use double quotes for keys and strings, remove trailing commas and comments, and check for missing brackets. |
| File rejected | Choose a file ending in `.json` and keep the input at or below 600 MiB. |
| No data to export | Add at least one field or value. An empty array or object has no columns to export. |
| Excel limit exceeded | Split the input or shorten long values. The export supports up to 1,048,575 data rows plus a header, 16,384 columns, and 32,767 characters per cell. |
| Download button disabled | Select or paste valid JSON and wait for validation to finish. Check the message below the input for details. |

## Project layout

- `index.html` and `src/style.css` — responsive interface and styles.
- `src/main.js` — file reading, paste input, preview, and download.
- `src/viewer.js` — Code, Tree, Table, Grid, and Graph views.
- `src/workbook.js` — JSON validation and XLSX generation using `fflate`.
- `src/workbook.test.js` — automated tests for parsing, validation, and workbook output.
- `.github/workflows/pages.yml` — production build and GitHub Pages deployment.
