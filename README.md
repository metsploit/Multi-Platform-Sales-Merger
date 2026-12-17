# Multi-Platform Sales Merger

An Excel workbook that combines sales dumps (CSV, XLS, XLSX) from different platforms into one clean table. You set it up on a Config sheet and refresh. No Power Query editing needed.

> File in this repo: `Dump_Extracter.xlsx`

## The Problem

Every platform exports sales data in its own layout: different columns in different positions, junk rows above the header, numbers stored as text with currency symbols. If you report across platforms, you end up opening each file, deleting rows, moving columns and pasting everything into one sheet. Doing that every week is slow and easy to get wrong.

## The Solution

One Config sheet tells the workbook how to read each file: which columns hold the data, how many rows to skip, which platform it is and which period it covers. One refresh then reads every selected file and builds a single standard table, tagged by platform and period.

## Features

- Reads `.csv`, `.xlsx` and `.xls` files from one folder.
- Config-driven: one row per file, no Power Query editing for day-to-day use.
- Picks five fields by column number: location, ASIN, product title, shipped COGS, shipped units. Use `0` to ignore a field a file doesn't have.
- Skips a configurable number of top rows per file.
- Cleans numbers stored as text (removes `₹`, spaces, commas; `(5)` becomes `-5`).
- Choose which files to include with a simple list, with two separate lists (normal and region view).
- Optional product mapping: converts units to cases using a case-size table.
- Optional city-to-location-to-region mapping, so the data can be summarised by region.
- Tags every row with the period you enter (day, week or month, whatever dates you type).
- Output tables feed straight into pivot tables.

## How It Works

1. Put your CSV / Excel dumps in one folder.
2. Add one row per file on the **Config** sheet.
3. List the files you want included on the **Which File to include** sheet.
4. (Optional) Fill the **Mapping** sheet.
5. Click **Data > Refresh All**.
6. Use the output sheets (**Weekly sales**, **Weekly sales Region**) or the **pivot** sheet.

## Logic

Everything below is how the Power Query code in the workbook works, query by query.

### Config sheet (`Table1`)

One row per file. Columns:

| Column | Meaning |
|---|---|
| Sheet Name | Exact file name including extension (for example `BB_Sales.csv`). This is what links Config to the folder. |
| Start Date / End Date | The period this file covers. |
| Year | Present in Config but not carried into the final output. |
| location, ASIN, Product Title, Shipped COGS, Shipped Units | Column number (counting from 1) where that field sits in the file. `0` or blank = file doesn't have it. |
| First Row Delete | Number of rows to skip from the top, **including the header row**, so the first row kept is the first data row. |
| City name | Fixed city text for files that have no location column (for example one Amazon file per city). |
| Platform | Platform label added to every row of that file. |

### Queries

| Query | What it does |
|---|---|
| `tblConfig` | Loads the Config table, sets Start/End Date as dates, and builds `Unique Date` = start date serial number + `-` + end date serial number (for example `46320-46326`). |
| `Sales_Folder` | Lists all files in the dump folder with `Content`, `Name` and `Extension`. |
| `Sales_All` | Left-joins the folder files to `tblConfig` on file name, expands the config settings, then calls `fxTransformFile` for each file using that file's settings. |
| `fxTransformFile` | The engine, described below. |
| `Weekly_Offtake`, `Weekly_Offtake_Region` | Each turns a named list on **Which File to include** into a list of file names. |
| `Weekly sales` | Takes `Sales_All`, keeps only files in `Weekly_Offtake`, and builds the final table (steps below). |
| `Weekly sales Region` | Identical to `Weekly sales` but filtered with `Weekly_Offtake_Region`. |
| `Refrence_1` | Product mapping table (`Table4`); `PID` is read as text. |
| `Refrence_2` | City mapping table (`Table5`): `Source_City_Name`, `Location`, `Region`. |
| `Amazon_list`, `All_files` | Copies of the Config table; not used by the other queries. |

### `fxTransformFile` step by step

Inputs: the file, its extension, rows to skip, and the five column numbers.

1. **Load raw rows with no header.**
   - `.csv`: read as UTF-8, comma-delimited.
   - `.xlsx` / `.xls`: read the **first sheet** only.
   - Any other extension returns an error ("Unsupported file type").
2. **Convert every column to text** so nothing is mis-typed on load.
3. **Skip rows**: skips `First Row Delete` rows (blank or 0 = skip none).
4. **Column numbers to names**: each column number is converted to the actual column name. `0`, blank or a number larger than the column count is ignored.
5. **Keep only the requested columns**, then rename them to `location`, `ASIN`, `Product Title`, `Shipped COGS`, `Shipped Units`.
6. **Clean numbers** in Shipped COGS and Shipped Units (`CleanToNumber`):
   - trims the text, removes `₹`, spaces and non-breaking spaces, and removes commas;
   - turns `(` into `-` and removes `)`;
   - returns blank if nothing is left;
   - tries to convert using the en-IN format, then en-US, then the default format; if all fail, the value becomes blank.

### Building the final table (`Weekly sales` / `Weekly sales Region`)

1. Keep only the files named in the include list.
2. Expand the cleaned columns from `fxTransformFile` (they get a `.1` suffix, for example `ASIN.1`).
3. Set Shipped COGS to number and Shipped Units to whole number (decimals are rounded).
4. Remove helper columns (file content, extension, Year, the config column numbers, First Row Delete, Start/End Date at a later step).
5. Merge `City name` and `location.1` into one column `location_1` (so files with a fixed city and files with a location column end up in the same field).
6. Left-join to `Refrence_1` on `ASIN.1` = `PID` to bring in `Case Conf.` (units per case). Products with no match get a blank case config.
7. Calculate `Cases Sold = Shipped Units / Case Conf.`; it is `0` if `Case Conf.` is `0` or the calculation fails.
8. Replace blanks with `0` in Shipped COGS, Shipped Units, Case Conf. and Cases Sold.
9. Reorder columns to: `Name, Platform, Unique Date, location_1, ASIN.1, Product Title.1, Shipped COGS.1, Shipped Units.1, Case Conf., Cases Sold`.

### Period labels (Date sheet)

`Unique Date` is stored as `startSerial-endSerial`. The **Date** sheet (`Table13`) uses the same key (`Start Date & -End Date`) and adds readable labels: month, year and a date range such as `04 - 10 May`. It currently lists weekly Sunday-to-Saturday ranges from 4 May 2025 to 14 Nov 2026; add rows for later periods. Because the period is just the dates you type in Config, you can use daily, weekly or monthly ranges.

### Data model and pivot

The workbook's data model relates `Weekly_sales.location_1` to `Refrence_2.Source_City_Name`, and `Weekly_sales.ASIN.1` to `Refrence_1.PID`. The **pivot** sheet shows Shipped COGS and Shipped Units for both outputs.

## Installation

1. Download `Dump_Extracter.xlsx` from this repo (https://github.com/metsploit/Multi-Platform-Sales-Merger).
2. Open it in desktop Excel and enable editing/content if prompted.
3. Change the folder path (see below).

**Set your folder path.** The folder in the file is the author's own path. Replace it with yours:
`Data > Queries & Connections > right-click Sales_Folder > Edit > Source step`, then enter your dump folder path.

## How to Use

1. Save your dump files (CSV / XLS / XLSX) into your folder.
2. Open **Config** and add one row per file. Example: a file where location is in column 2, ASIN in column 8, product title in column 9, units in column 11 and COGS in column 13, with one row to skip, gets `2, 8, 9, 13, 11` and `1` for First Row Delete. Fill Start Date, End Date and Platform.
3. Open **Which File to include** and list the files for each output (**Weekly_Offtake** and **Weekly_Offtake_Region**). File names must match Config exactly.
4. (Optional) Fill the **Mapping** sheet:
   - Product table: `Platform, PID, Platform Product Title, Product name, Category, Case Conf., Case type`. The file in this repo ships with this table empty, so add your own products; until then `Cases Sold` is `0`.
   - City table: `Source_City_Name, Location, Region`.
5. Click **Data > Refresh All**.
6. Use the **Weekly sales** / **Weekly sales Region** sheets or the **pivot** sheet.

## Requirements

- Desktop Excel with Power Query (Get & Transform) and the data model.
- Microsoft 365 or Excel 2021 or later for the Date sheet formulas (they use `LET`).
- Your dump files in one folder.

Not verified: behaviour on Excel for Mac or older Excel versions.

## Screenshots

`[ADD SCREENSHOT: Config sheet]`
`[ADD SCREENSHOT: Which File to include]`
`[ADD SCREENSHOT: Final combined table]`
`[ADD SCREENSHOT: Pivot]`

## Limitations

- Only five fields are extracted (location, ASIN, product title, shipped COGS, shipped units). Adding a field means editing the M code in `fxTransformFile`.
- Excel files are read from the **first sheet** only. CSV must be UTF-8 and comma-delimited.
- Supported extensions: `.csv`, `.xlsx`, `.xls`.
- Product mapping matches on PID only (the Platform column in the mapping table is not used), so the same PID on two platforms would share one case configuration.
- The folder path must be set by each user.
- `Weekly sales` and `Weekly sales Region` repeat the same steps and differ only in the include list.
- Output column names keep a `.1` suffix (for example `ASIN.1`).
- Shipped Units is converted to whole numbers.
- Periods are labels taken from the dates you enter; the tool does not split a file into days, weeks or months.

## License

`[ADD LICENSE: not specified yet]`
