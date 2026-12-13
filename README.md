# RowMend

I built RowMend to help people review CSV and Excel files before using them in reports or other systems. RowMend flags missing entries, duplicate keys, extra spaces and inconsistent capitalization. Each proposed change needs review. Download the cleaned data and a separate change log.

## Demo

In this 51-second walkthrough, I use a fictional inventory to review a missing date, approve two spacing fixes, check the change history, and export a CSV. [Watch the RowMend demo](https://github.com/KidistZewdu/project-demos#rowmend)

## Run

Use Node.js 22.12 or newer.

```sh
npm ci
npm run dev
```

Open [RowMend](http://127.0.0.1:4210/). The app starts with a fictional inventory spreadsheet. Use **Open file** to review your own file.

1. In **Review**, select a flagged cell or use the issue arrows. Apply a suggestion or enter a value yourself. Open **Batch fixes** to preview and select multiple spacing and capitalization fixes. A row can be removed as a duplicate when its cells match the earlier row.
2. In **Rule sets**, choose the required columns, a duplicate key and columns with consistent labels. Save the rule set to use on another file with matching column names.
3. In **Changes**, review edits, undo the last edit or batch on the current sheet, or download a change log. The log lists each edited cell, including cells changed in a batch.
4. Use **Export data** to save the current sheet as CSV or the whole workbook as XLSX.

## Data and file handling

- Files are read in a browser worker. The app sends no file contents to a server. A refresh starts a new review, and saved rule sets stay in this browser.
- The first populated row is used for headers. The file limit is 5 MB, with 5,000 data rows and 80 columns per sheet. XLSX review supports up to 12 worksheets and 300,000 cells in total.
- Exports contain reviewed values and headers. They omit Excel styling, formulas, charts and blank worksheets. Formula results are included when the workbook has saved those values. CSV text that could be read as a formula receives a leading apostrophe.
- Duplicate keys are compared with surrounding whitespace and case normalized. Label suggestions use the most common capitalization among matching values.

Run `npm test` for checks, undo, profiles and import/export tests. Run `npm run build` for a static build under `dist/`. Run `npm run preview` to open the built app.
