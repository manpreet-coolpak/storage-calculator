# Storage Calculator (TypeScript Node.js)

A simple console app that reads an Excel file with multiple worksheets and calculates pallet totals grouped by `CustomerCode`.

## What it does

- Prompts for an input Excel file.
- Prompts for IN worksheet range (default: `1-7`, inclusive).
- Prompts for OUT worksheet range (default: `8-9`, inclusive).
- Prompts for closing worksheet index (default: `10`, meaning 10th worksheet).
- Sums `NumberOfPallets` grouped by `CustomerCode`.
- Computes:
  - `INs total`
  - `OUTs total`
  - `INs total - OUTs total`
  - `Closing`
  - `Diff = (INs total - OUTs total) - Closing`
- Writes the output to a new Excel file.

## Output columns

The output workbook has one sheet named `Summary` and these columns:

1. `CustomerCode`
2. `INs total`
3. `OUTs total`
4. `INs total - OUTs total`
5. `Closing`
6. `Diff`

## Prerequisites

- Node.js 18+

## Install

```bash
npm install
```

## How to use

1. Prepare an Excel workbook that contains the worksheets you want to process.
2. Make sure each relevant worksheet has these headers:
   - `CustomerCode`
   - `NumberOfPallets`
3. Start the CLI:

```bash
npm run dev
```

4. When prompted for `Input Excel file path`, enter the path to your workbook, for example:

```text
.\Test-Result.xlsx
```

5. Worksheet numbers are based on workbook order, starting at `1`. When prompted for `IN worksheets range (inclusive)`, enter the worksheet index range to treat as IN sheets, or press Enter to accept the default `1-7`.
6. When prompted for `OUT worksheets range (inclusive)`, enter the worksheet index range to treat as OUT sheets, or press Enter to accept the default `8-9`.
7. When prompted for `Closing worksheet index`, enter the worksheet number for the closing sheet, or press Enter to accept the default `10`.
8. When prompted for `Output Excel file path`, enter the output file name or path, or press Enter to accept the default `storage-summary.xlsx`.
9. Wait for the calculation to finish. The CLI prints the input file used, the resolved IN and OUT sheet names, the closing sheet name, the output file path, and how many customers were processed.
10. Open the generated output workbook. The `Summary` sheet contains:
    - `CustomerCode`
    - `INs total`
    - `OUTs total`
    - `INs total - OUTs total`
    - `Closing`
    - `Diff`

## Run in development

```bash
npm run dev
```

## Build and run

```bash
npm run build
npm start
```

## Notes and assumptions

- Worksheet ranges are 1-based and inclusive, based on worksheet order in the workbook.
- The app reads `CustomerCode` and `NumberOfPallets` case-insensitively by header name.
- Empty or missing `CustomerCode` values throw an error with sheet and row details.
- Non-numeric `NumberOfPallets` values are treated as `0`.
