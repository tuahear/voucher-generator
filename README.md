# Voucher Generator

Browser-only Excel processor for cash voucher workbooks.

- Auto-detects supported input format and sheet.
- Produces one unified workbook with `Vouchers` and `Summary` sheets.
- Keeps uploaded files in the browser; no server storage.

## Supported Input

The processor supports three workbook layouts:

- Format 1: `Template` rows plus `Master data` lookup sheet.
- Format 2: `Master` lookup sheet plus `VAT` / `Non` day-column sheets.
- Format 3: `Master` lookup sheet plus one day-column total sheet.

Users do not select format or sheet. The app detects them from workbook headers.

## Month And Year

Formats 2 and 3 only contain day numbers in the sheet columns, so month/year must come from the file name.

Accepted examples:

- `orders-Nov68.xlsx`
- `orders-1168.xlsx`
- `purchase-plan-Nov68.xlsx`

If the app cannot find month/year in the file name, it stops with an explicit error instead of guessing.

## Privacy

All processing happens locally in the browser. Files are not uploaded or stored. Real customer workbooks and local fixtures must stay outside git; use `local-fixtures/` for private manual testing.

Generated voucher headers use public-safe placeholders (`Company Name`, `Company Address`) so the repository does not ship private identity data.

For future maintainers and agents: never commit, export, copy, or generate real customer workbook data, private example rows, local file paths, names, addresses, vendors, or uploaded Excel files into this public repository. Use synthetic fixtures only, and scan for private strings before pushing.

## Development

```bash
pnpm install
pnpm test
pnpm dev
```

## GitHub Pages

Pushing to `main` runs the Pages workflow and deploys the static web app from `apps/web/dist` once GitHub Pages is enabled for the repository.
