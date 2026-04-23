# Excel to Tally XML Converter

This is a static, client-side web app that converts a GSTR-2B style purchase workbook into Tally import files.

It is now arranged in a deployment-ready format for free hosting platforms like Vercel, Netlify, and GitHub Pages.

## What it generates

- `supplier-ledgers.xml`
- `purchase-vouchers.xml`
- `review-report.xlsx`
- `tally-import-bundle.zip`

## Expected input columns

- Supplier Name
- GSTIN
- Invoice Number
- Invoice Date
- Taxable Value
- CGST Amount
- SGST Amount
- IGST Amount
- Total Amount

## Validation rules

- Checks required fields
- Validates GSTIN length and format
- Parses invoice dates from common Excel and text formats
- Detects duplicate invoices using `GSTIN + Invoice Number + Invoice Date`
- Flags mixed or incomplete GST breakup
- Flags zero-GST rows as reverse-charge candidates
- Adds round-off ledger entries when mismatch is within a small tolerance

## Tally import flow

1. Generate the ZIP from the web app.
2. Import `01_supplier-ledgers.xml` into Tally as **Masters**.
3. Import `02_purchase-vouchers.xml` into Tally as **Vouchers**.
4. Review `03_review-report.xlsx` for warnings and skipped rows.

## Important setup note

The generated vouchers map to configurable ledger names such as:

- `Purchase A/c`
- `Input CGST`
- `Input SGST`
- `Input IGST`
- `Round Off`

These ledgers should already exist in Tally with the correct GST/statutory configuration for your company.

## Free deployment options

Because this app is fully static, it can be deployed on:

- Vercel free tier
- Netlify free tier
- GitHub Pages
- Cloudflare Pages

No server, database, or paid backend is required.

## Fastest usable deployment path

1. Upload this full folder to a new GitHub repository.
2. Import the repository into Vercel.
3. Deploy with default settings.

For platform-by-platform steps, see `DEPLOYMENT.md`.

## Source references used for XML shape

- [Tally XML Integration](https://help.tallysolutions.com/xml-integration/)
- [Tally Sample XML](https://help.tallysolutions.com/sample-xml/)
- [Tally Import Data FAQ](https://help.tallysolutions.com/import-data-faq/)
- [GST schema changes reference](https://help.tallysolutions.com/developer-reference/schema-and-invoice-changes/gst-schema/)
