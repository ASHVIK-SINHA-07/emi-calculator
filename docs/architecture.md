# Architecture

Technical documentation for the EMI Calculator application.

## Overview

A single-page web application that calculates Equated Monthly Installments (EMI) for loans and generates professional Excel reports. Built with vanilla HTML5, CSS3, and JavaScript. The only external dependency is ExcelJS (loaded via CDN) for spreadsheet generation.

## Folder Structure

```
project/
├── index.html                  # Entry point — semantic HTML structure
├── css/
│   └── styles.css              # Design system (colors, typography, layout)
├── js/
│   ├── emi-calculator.js       # Pure calculation logic (no DOM)
│   ├── excel-generator.js      # ExcelJS workbook builder
│   └── ui-controller.js        # DOM events, validation, ARIA sync
├── assets/                     # Reserved for icons, images, fonts
├── docs/
│   └── architecture.md         # This file
└── README.md                   # Project overview and setup instructions
```

### Why this structure?

- **Flat and predictable** — every file type lives in its own directory.
- **Separated concerns** — calculation logic is isolated from UI and export logic. Any module can be tested or replaced independently.
- **No build step** — the browser loads everything directly; no bundler, transpiler, or package manager required.
- **Asset-ready** — the `assets/` directory exists as a convention for future images, icons, or downloadable files.

## Module Architecture

```
┌─────────────────────────────────────────────────────────┐
│                    index.html                           │
│                                                         │
│  Loads (in order):                                      │
│    1. ExcelJS (CDN)                                     │
│    2. emi-calculator.js  → window.EMICalculator          │
│    3. excel-generator.js → window.ExcelGenerator         │
│    4. ui-controller.js   → window.UIController           │
└─────────────────────────────────────────────────────────┘
```

### Module Dependency Graph

```
ui-controller.js
├── EMICalculator    (validateInputs, calculateEMI, formatCurrencyINR)
└── ExcelGenerator   (generate)
      └── EMICalculator  (generateAmortizationSchedule, calculateEMI)
            └── (pure math, no dependencies)
```

| Module | Responsibility | DOM Access | Dependencies |
|--------|---------------|------------|-------------|
| `emi-calculator.js` | EMI formula, amortization schedule, validation, currency formatting | None | None |
| `excel-generator.js` | Workbook creation, styling, download trigger | Minimal (creates download link) | ExcelJS, EMICalculator |
| `ui-controller.js` | Form events, results display, ARIA sync, Excel button | Full | EMICalculator, ExcelGenerator |

## Data Flow

```
┌─────────────────────────────────────────────────────┐
│                    <form>                           │
│                                                     │
│  [ Principal ]  [ Rate ]  [ Tenure ]                │
│                                                     │
│  [ Calculate EMI ]                                  │
└───────────────┬─────────────────────────────────────┘
                │ submit event
                ▼
┌─────────────────────────────────────────────────────┐
│            ui-controller.js                         │
│                                                     │
│  1. validateForm()                                  │
│     └─ calls EMICalculator.validateInputs()         │
│        ├─ invalid → reportValidity() + hide         │
│        └─ valid   ↓                                 │
│  2. EMICalculator.calculateEMI(P, r, n)             │
│     └─ returns { emi, totalInterest, totalPayable } │
│  3. showResults(result)                             │
│     └─ formatCurrencyINR() + show Excel button      │
└───────────────┬─────────────────────────────────────┘
                │
                ▼
┌───────────────────────────────────────────────────┐
│         Results Panel                             │
│                                                   │
│  Monthly EMI      ₹2,42,953                       │
│  Total Interest   ₹5,65,873                       │
│  Total Payable    ₹58,30,873                      │
│                                                   │
│  [ Generate Excel Report ]                        │
└───────────────┬───────────────────────────────────┘
                │ click
                ▼
┌───────────────────────────────────────────────────┐
│         excel-generator.js                        │
│                                                   │
│  1. EMICalculator.generateAmortizationSchedule()  │
│  2. Create ExcelJS Workbook                       │
│  3. Build "EMI Summary" sheet (styled report)     │
│  4. Build "Amortization Schedule" sheet (table)   │
│  5. writeBuffer() → Blob → download              │
└───────────────────────────────────────────────────┘
```

## Excel Workbook Structure

### Sheet 1: EMI Summary

A client-facing report laid out like a professional financial document:

| Rows | Content | Styling |
|------|---------|---------|
| 2–5 | Header block (company, title, date, prepared by) | Dark navy (#1B2A4A) background, white text |
| 7 | "LOAN DETAILS" section header | Teal (#2E7D6F) background |
| 8–11 | Principal, rate, tenure, monthly rate | Alternating white/grey rows |
| 13 | "RESULTS" section header | Teal background |
| 14–16 | EMI, total interest, total payable | Light teal tint, bold values |
| 18 | Disclaimer footnote | Italic, muted grey |

### Sheet 2: Amortization Schedule

| Feature | Detail |
|---------|--------|
| Columns | Month, Opening Balance, Principal, Interest, EMI, Closing Balance |
| Header | Frozen row, dark navy background |
| Rows | Alternating white/grey, currency formatted (₹) |
| Filters | Auto-filter enabled on all columns |
| Format | Indian Rupee with 2 decimal places |

### Styling Strategy

- **Font**: Calibri throughout (professional, widely available)
- **Colours**: Navy headers → Teal sections → White body → Grey alternating
- **Numbers**: Custom `₹#,##,##0` format for Indian grouping
- **Layout**: Gutter columns (A, D) for visual padding
- **Print**: A4 portrait, fit-to-page, margins set

## Key Design Decisions

### ExcelJS over SheetJS

ExcelJS was chosen because it provides full cell-level styling (fonts, fills, borders, number formats, merged cells) out of the box. SheetJS's open-source version has limited styling support and requires the paid "Pro" edition for comparable features.

### Module pattern over ES Modules

The app uses IIFEs attached to `window` instead of ES `import/export` because:
1. ES modules require a server (no `file://` protocol support)
2. No build step needed
3. Load order via `<script>` tags is explicit and simple

### Amortization schedule as second sheet

Rather than a separate page in the UI, the amortization schedule lives exclusively in the Excel export. This keeps the web UI minimal while providing full detail in the downloadable report.

### Indian Rupee format in Excel

Excel's built-in `₹#,##0` doesn't support lakh/crore grouping. The custom format `₹#,##,##0` correctly groups digits as 1,23,45,678 for Indian convention.

## Scalability

### Adding a chart sheet

ExcelJS doesn't natively support charts, but you can:
1. Add a Chart.js `<canvas>` to the web UI
2. Or use a library like `exceljs-chart` to embed charts in the workbook

### Company branding

To replace the placeholder company name:
1. Update `buildSummarySheet()` in `excel-generator.js`
2. For a logo, use `workbook.addImage()` and `ws.addImage()` with ExcelJS

### Multi-currency

1. Add a currency selector in the UI
2. Pass the selected locale/currency to `formatCurrencyINR()` (rename to `formatCurrency()`)
3. Update `INR_FORMAT` in `excel-generator.js` to match the selected currency

### Persistence

To remember the user's last inputs:
1. Save values to `localStorage` on each calculation
2. Restore values on `DOMContentLoaded` in `UIController.init()`
