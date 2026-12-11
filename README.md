# SheetShift — JSON to Excel

Upload or drop a `.json` file, or paste JSON, to preview and download a standard `.xlsx` workbook. Conversion runs locally in the browser; there is no backend or file upload to a server. Inputs are limited to 10 MB.

Arrays become rows, and object keys become columns. A single object becomes one row. Standalone scalar values and array entries that aren't objects go into a `value` column. Nested objects and arrays are stored as JSON text. Null and missing values become blank cells. Use JSON strings for long IDs or numbers that must retain exact digits.

## Development

```sh
npm ci
npm run dev
npm test
npm run build
```

## GitHub Pages

In the repository, open **Settings → Pages** and select **GitHub Actions** as the source. The included workflow tests, builds, and deploys the site on pushes to `main`. The production build in `dist/` can also be served by any static host.
