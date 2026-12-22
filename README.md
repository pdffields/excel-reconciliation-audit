# excel-reconciliation-audit

Zero-dependency Node.js (`>=18`) MIT CLI to audit Excel (`.xlsx`) bank reconciliation workbooks before client or CPA delivery. Uses Node's built-in `zlib` with strict byte caps to inspect worksheets for formula error cells (`#REF!`, `#VALUE!`, `#NAME?`, `#N/A`, `#DIV/0!`, `#NUM!`), hidden sheets, external workbook links, and VBA macros.

Need to build reconciled bank statement Excel `.xlsx` workbooks locally in your browser with zero uploads? Use the web companion at **[pdffields.com/bank-reconciliation-excel](https://www.pdffields.com/bank-reconciliation-excel)**.

## Quick Start

```bash
node cli.mjs reconciliation.xlsx
node cli.mjs reconciliation.xlsx --json
```

## Run Tests

```bash
npm test
```

## License

MIT License - Copyright (c) 2026 [PDFFields](https://www.pdffields.com)
