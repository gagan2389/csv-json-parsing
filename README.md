# excel-json-parsing

> Turn a **CSV**, **Excel (.xlsx)**, or **XML** file into clean **JSON** — right in the browser, with **zero dependencies**.

No external libraries. No server. The file never leaves the user's device — it's
parsed locally using only built-in browser features. That makes it safe for
sensitive spreadsheets.

You also get full control over the output:

1. **Upload** a file → it's converted to JSON automatically.
2. **Pick the header row** and where the data starts.
3. **View the JSON** live.
4. **Rename fields** (the JSON keys) and include/exclude any column.

---

## Table of contents

- [Install](#install)
- [Quick start (3 steps)](#quick-start-3-steps)
- [Step-by-step guide](#step-by-step-guide)
- [Try the visual demo](#try-the-visual-demo)
- [Supported formats](#supported-formats)
- [API reference](#api-reference)
- [Requirements](#requirements)
- [For maintainers: publishing](#for-maintainers-publishing)
- [License](#license)

---

## Install

```bash
npm i excel-json-parsing
```

(or `pnpm add excel-json-parsing` / `yarn add excel-json-parsing`)

---

## Quick start (3 steps)

```js
import { parseFile, buildDefaultConfig, toRecords } from "excel-json-parsing"

// `file` is a File object — e.g. from <input type="file"> or a drag-and-drop event.

// 1. Parse the file into a grid of rows/columns
const result = await parseFile(file)
const grid = result.sheets[0].grid          // string[][]

// 2. Auto-detect the header row, columns and default field names
const config = buildDefaultConfig(grid)

// 3. Convert to JSON
const json = toRecords(grid, config)
console.log(json)
// -> [ { id: 1, name: "Alpha", active: true }, ... ]
```

A complete file-input example:

```html
<input type="file" id="picker" accept=".csv,.tsv,.xlsx,.xml" />

<script type="module">
	import { parseFile, buildDefaultConfig, toRecords } from "excel-json-parsing"

	document.getElementById("picker").addEventListener("change", async (e) => {
		const file = e.target.files[0]
		const result = await parseFile(file)
		const grid = result.sheets[0].grid
		const json = toRecords(grid, buildDefaultConfig(grid))
		console.log(json)
	})
</script>
```

---

## Step-by-step guide

### 1. Upload / parse a file

```js
const result = await parseFile(file)
```

`result` looks like:

```js
{
	kind: "table",            // "table" for CSV/Excel, "xml" for XML
	sheets: [
		{ name: "Sheet1", grid: [ ["id","name"], ["1","Alpha"] ] }
	]
}
```

- **Excel**: one entry in `sheets` per worksheet.
- **XML**: each repeated record element becomes a "sheet" (e.g. `<item>` repeated
  40 times → `{ name: "item (40)", grid }`).

Pick the sheet you want: `const grid = result.sheets[0].grid`.

### 2. Choose the header row and which columns to keep

`buildDefaultConfig(grid)` guesses everything for you, then you tweak it:

```js
const config = buildDefaultConfig(grid)

config.headerRowIndex   = 1   // 2nd row holds the column titles (0-based)
config.dataStartRowIndex = 2  // data starts on the 3rd row (0-based)
config.columns[2].include = false   // drop the 3rd column
```

### 3. Choose the field names (the JSON keys)

Each column has a `fieldName` — that becomes the key in the JSON:

```js
config.columns[0].fieldName = "id"
config.columns[1].fieldName = "fullName"
```

### 4. View / get the JSON

```js
config.coerceTypes = true     // "12" -> 12, "true" -> true, "" -> null  (default: true)

const json = toRecords(grid, config)
```

Set `config.coerceTypes = false` if you want every value kept as a plain string.

---

## Try the visual demo

The repo includes a ready-made UI (`index.html`) that does all four steps with
no code:

```bash
git clone https://github.com/gagan2389/csv-json-parsing
cd csv-json-parsing
```

Then just **double-click `index.html`** (or run `npm run demo` to serve it).
Upload a file, click a row to set it as the header, rename fields, and copy or
download the JSON.

---

## Supported formats

| Format | Extension | Notes |
|--------|-----------|-------|
| CSV / TSV | `.csv`, `.tsv` | Delimiter auto-detected (`,` `\t` `;` `\|`). Handles quotes, escaped quotes, embedded newlines. |
| Excel | `.xlsx` | Modern Excel. Reads all sheets, shared strings, numbers & booleans. |
| XML | `.xml` | Auto-detects the repeated record element; child elements & attributes become fields. |
| Legacy Excel | `.xls` | **Not supported** (old binary format). The library throws a clear message asking you to re-save as `.xlsx` or `.csv`. |

---

## API reference

```ts
import {
	parseFile,
	buildDefaultConfig,
	toRecords,
	detectFormat,
	parseCsv,
} from "excel-json-parsing"
```

| Function | Signature | What it does |
|----------|-----------|--------------|
| `parseFile` | `(file: File) => Promise<ParseResult>` | Detects the format and parses the file into sheets/grids. |
| `buildDefaultConfig` | `(grid, sheetIndex?) => MappingConfig` | Guesses a sensible header row, columns and field names. |
| `toRecords` | `(grid, config) => object[]` | Applies the config and returns the JSON records. |
| `detectFormat` | `(name, bytes?) => "csv" \| "xlsx" \| "xml" \| "xls"` | Detects the format from name/bytes. |
| `parseCsv` | `(text) => string[][]` | Parses raw CSV/TSV text into a grid. |

```ts
type MappingConfig = {
	sheetIndex: number
	headerRowIndex: number      // 0-based row used for the column titles
	dataStartRowIndex: number   // 0-based row where data begins
	columns: { sourceIndex: number; fieldName: string; include: boolean }[]
	coerceTypes: boolean        // infer number / boolean / null
}
```

---

## Requirements

This library runs in the **browser** (or any environment with `DecompressionStream`
and `DOMParser` — e.g. a Vite/webpack app, or a modern WebView).

Minimum browsers (needed for `.xlsx`):

- Chrome / Edge 80+
- Firefox 113+
- Safari 16.4+

CSV and XML work anywhere `DOMParser` exists.

---

## For maintainers: publishing

To publish a new version to npm:

```bash
npm login                 # one time
npm version patch         # bump version (patch | minor | major)
npm publish               # publish to the npm registry
git push --follow-tags    # push the version commit + tag to GitHub
```

> The package name on npm is **`excel-json-parsing`** (the GitHub repo is
> `csv-json-parsing`).

---

## License

[MIT](./LICENSE) © Gagan Gupta
