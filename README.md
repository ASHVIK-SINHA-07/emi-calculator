# EMI Calculator

A minimal, production-ready EMI (Equated Monthly Installment) calculator built with vanilla HTML, CSS, and JavaScript. Features professional Excel report generation with a styled amortization schedule.

## Overview

Calculate monthly loan payments instantly by entering the loan amount, annual interest rate, and tenure in months. The calculator uses the standard amortization formula, formats output in Indian numbering (₹ symbol with lakhs/crores grouping), and exports professionally styled Excel workbooks.

## Quick Start

No build step required. Just open the file in a browser:

```bash
# Clone the repository
git clone https://github.com/<your-username>/emi-calculator.git
cd emi-calculator

# Open in default browser
open index.html         # macOS
xdg-open index.html     # Linux
start index.html        # Windows
```

Or serve it locally with any static file server:

```bash
# Using Python
python3 -m http.server 8000

# Using Node.js (npx, no install needed)
npx -y serve .

# Then visit http://localhost:8000
```

> **Note**: The Excel report feature requires a network connection on first load to fetch ExcelJS from the CDN. After the first load, the browser cache handles subsequent visits.

## Formula

```
EMI = P × r × (1 + r)^n / ((1 + r)^n − 1)
```

| Variable | Description                                    |
| -------- | ---------------------------------------------- |
| `P`      | Principal (loan amount)                        |
| `r`      | Monthly interest rate (`annual_rate / 12 / 100`) |
| `n`      | Number of monthly installments                 |

### Verification

| Input     | Value      |
| --------- | ---------- |
| Principal | ₹52,65,000 |
| Rate      | 10% p.a.   |
| Tenure    | 24 months  |
| **EMI**   | **₹2,42,953** |

## Project Structure

```
project/
├── index.html              # Single-page application
├── css/
│   └── styles.css          # Design system and layout
├── js/
│   ├── emi-calculator.js   # Pure calculation logic (no DOM)
│   ├── excel-generator.js  # ExcelJS workbook builder
│   └── ui-controller.js    # DOM events, validation, ARIA sync
├── assets/                 # Reserved for future assets
├── docs/
│   └── architecture.md     # Technical architecture documentation
└── README.md               # This file
```

### Module Responsibilities

| Module | Role |
|--------|------|
| `emi-calculator.js` | EMI formula, amortization schedule, validation, currency formatting |
| `excel-generator.js` | Workbook creation, professional styling, auto-download |
| `ui-controller.js` | Form events, results display, ARIA sync, Excel button |

## Features

- **Instant calculation** — results appear on form submit
- **Indian numbering** — ₹52,65,000 format via `Intl.NumberFormat("en-IN")`
- **Professional Excel reports** — styled two-sheet workbook with EMI Summary and Amortization Schedule
- **Keyboard friendly** — Enter key triggers calculation, auto-focus on load
- **Accessible** — semantic HTML, ARIA attributes, visible focus states
- **Responsive** — clean layout from 320px to 1440px+
- **Dark theme** — professional design inspired by Stripe / Linear / Vercel

### Excel Report Details

The "Generate Excel Report" button produces a client-facing `.xlsx` workbook:

- **Sheet 1 — EMI Summary**: Company header, loan details, highlighted results with Indian Rupee formatting
- **Sheet 2 — Amortization Schedule**: Month-by-month breakdown with frozen headers, auto-filters, and alternating row colours

## Dependencies

| Dependency | Version | Purpose | Loaded via | Security |
|-----------|---------|---------|-----------|----------|
| ExcelJS | 4.4.0 | Client-side Excel generation | CDN (jsDelivr) | SRI (SHA-384 Hash) |

All other functionality uses native browser APIs — zero npm packages.

## Deployment

### GitHub Pages

1. Push the repository to GitHub.
2. Go to **Settings → Pages**.
3. Under **Source**, select `main` branch, root (`/`).
4. Click **Save**. Your site will be live at `https://<username>.github.io/<repo>/`.

### Netlify

1. Connect your GitHub repository at [app.netlify.com](https://app.netlify.com).
2. Set **Build command** to _(leave empty)_.
3. Set **Publish directory** to `.` (root).
4. Click **Deploy site**.

Or use the CLI:

```bash
npx -y netlify-cli deploy --dir=. --prod
```

### Vercel

1. Import the repository at [vercel.com/new](https://vercel.com/new).
2. Framework preset: **Other**.
3. Output directory: `.` (root).
4. Click **Deploy**.

Or use the CLI:

```bash
npx -y vercel --prod
```

## Browser Support

Works in all modern browsers (Chrome 119+, Edge 119+, Firefox 88+, Safari 16.5+).

Uses `:user-invalid` / `:user-valid` CSS pseudo-classes (Baseline Widely Available since Nov 2023).

## Future Improvements

- Light / dark mode toggle
- EMI breakdown chart (principal vs interest over time)
- Company logo in Excel report header
- Loan comparison (side-by-side)
- PWA support (offline capable)
- Share / export results as PDF
- Multi-currency support
- Amortization schedule in the web UI

## License

MIT
