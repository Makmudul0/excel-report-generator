# excel report generator

I often get data as a csv file and then someone asks for it in Excel. This small script turns a csv file into an xlsx report with a data sheet and a summary sheet.

It uses only the Python standard library. The xlsx file is written directly so there is nothing to install.

## What it does

- reads a csv file with a header row
- guesses comma, semicolon, tab or pipe separated files
- writes the data with a bold header, filters and a frozen top row
- sets column widths from the content
- keeps numbers as numbers so Excel can add them up
- keeps codes like 00123 as text so the leading zeros stay
- adds a summary sheet with row count, column count and totals for numeric columns
- the summary shows count, sum, average, min and max for each numeric column

## Usage

```bash
python3 excel_report.py sample/sales.csv -o sample/report.xlsx --sheet sales
```

Options:

- `-o` or `--output` sets the output file name. Default is `report.xlsx`.
- `--sheet` sets the name of the data sheet. Default is `data`.

## Sample

The sample folder has a small sales csv and the report made from it. Open `sample/report.xlsx` to see the sales sheet and the summary sheet.

## Notes

Prices with commas like 1,250.50 are read as numbers. Semicolon files with amounts like 1.250,50 also work. Empty rows in the csv are skipped. If the file is missing or empty the script exits with code 2 and prints the reason.
