# Binary Arithmetic Calculator

A GitHub Pages–ready single-page application that performs exact binary arithmetic (addition, multiplication, subtraction) with column-by-column verification, and generates a detailed Excel workbook (.xlsx) showing every step.

## Features

- **Exact binary arithmetic** — No floating-point errors; uses exact rational arithmetic (Fractions) for fractional binary numbers
- **Column-by-column verification** — Every carry/borrow is shown and validated with Excel formulas that recalculate live
- **Three operations** — Addition, Multiplication, Subtraction (with proper handling of A < B)
- **Fractional binary support** — Enter numbers like `101.01` or `101,01` (both `.` and `,` accepted as binary point)
- **Downloadable .xlsx** — Generated workbook mirrors the Python original (`binary_arithmetic_formulas.py`) with:
  - Summary of operands and results in both binary and decimal
  - Long arithmetic layout (partial products for multiplication, carries for addition, borrows for subtraction)
  - Verification table converting binary → decimal via positional expansion
  - Column-level checks with `PASS`/`FAIL` formulas
- **No build step** — Pure HTML/JS, loads SheetJS + JSZip from CDN

## Live Demo

Deploy to GitHub Pages:

1. Push this folder (`page/`) to a repository
2. Enable GitHub Pages in Settings → Pages → Deploy from branch
3. The page will be available at `https://<user>.github.io/<repo>/`

Or open `index.html` directly in a browser (Excel download works via Blob API).

## Usage

1. Enter first binary number (e.g., `1101110` or `101.01`)
2. Enter second binary number (e.g., `10100` or `100.001`)
3. Click **Calculate & Generate Excel**
4. View results in the three tabs (Addition / Multiplication / Subtraction)
5. Click **Download .xlsx** to save the workbook

## Example Inputs

| A | B | Notes |
|---|---|-------|
| `1101110` | `10100` | Classic example from the Python script |
| `1010110.001` | `100001` | Fractional binary |
| `1.01` | `1.01` | Simple fractions |
| `0.001` | `0.111` | Pure fractions |

## Architecture

```
index.html
├── Binary arithmetic engine (ported from Python)
│   ├── parseBinary() — parsing with validation
│   ├── add() / subtract() / multiply() — column-wise with carries/borrows
│   ├── expand() — exact dyadic fraction → Fraction
│   └── calculations() — orchestrates all three operations + verification
├── Excel generator (mirrors Python's make_sheet / make_excel)
│   ├── makeSheet() — builds worksheet XML with formulas
│   └── JSZip — packages [Content_Types].xml, _rels/, xl/ into .xlsx
└── UI
    ├── Two inputs with live validation
    ├── Three operation tabs with results
    └── Download button (Blob → saveAs)
```

## Dependencies (loaded from CDN)

- [SheetJS (xlsx)](https://sheetjs.com/) — `xlsx.full.min.js` for potential future use
- [JSZip](https://stuk.github.io/jszip/) — ES module for zip packaging

## Python Parity

This is a faithful port of [`binary_arithmetic_formulas.py`](../binary_arithmetic_formulas.py). Both produce byte-for-byte equivalent `.xlsx` files (modulo zip timestamps) for the same inputs.

Run the Python version:
```bash
python3 binary_arithmetic_formulas.py 1101110 10100 -o binary_arithmetic.xlsx
```

## License

MIT — feel free to use, modify, deploy.