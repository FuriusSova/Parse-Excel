# Excel worksheet exporter

Convert a worksheet from one Excel workbook into three files in `parsedFiles/`. The JSON file holds an array of records, the CSV file holds a table and the text file lists each record as field–value pairs.

**Back up previous results first.** [index.js](index.js) deletes every file in `parsedFiles/` before writing `data.json`, `data.csv` and `data.txt`.

## Export a worksheet

1. Replace the placeholder in `filesForParsing/` with exactly one `.xlsx` file. Hidden files also count.
2. From the project root, run `npm ci` and then `node index.js` using Node.js and npm. The repository also contains packaged launchers for Windows, Linux and macOS.
3. Choose the sheet by its printed number, starting at **0**.
4. Enter the last row number to include, or `0` for all rows. Enter the final column letter, or press Enter for all columns.

For example, enter `0`, `0`, then `C` to export columns A through C from the first sheet.

## Prepare the data

Use a continuous table starting at A1 with unique headers in row 1 and text values below. The parser calls `.replace()` on values and handles only single-letter columns. Numeric cells can cause errors and missing cells can shift fields. Check the first and last exported records against the workbook.
