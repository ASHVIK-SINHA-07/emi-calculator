/**
 * EMI Calculator — Excel Report Generator
 * ============================================================
 *
 * Generates a professionally styled Excel workbook using ExcelJS.
 * The workbook contains two worksheets:
 *
 *   1. "EMI Summary" — A corporate dashboard report:
 *      - Clean professional header block with APEX branding
 *      - Side-by-side executive layout (Loan Specifications vs Metrics)
 *      - Highlighted Monthly EMI (primary KPI) with soft green background
 *      - Dynamic Excel formulas for summary calculations
 *      - Muted disclaimer and assumptions area
 *
 *   2. "Amortization Schedule" — A complete month-by-month table:
 *      - Structured metadata header listing principal, rate, term
 *      - Frozen header and parameter row (top 4 rows)
 *      - Auto-filters enabled across all columns
 *      - Alternating row styling using slate-grey background
 *      - Dynamic "Totals" row at the bottom with accounting double-underlines
 *
 * ============================================================
 */

"use strict";

const ExcelGenerator = (() => {

  /* ── Design Tokens ──────────────────────────────────────── */

  const COLORS = {
    headerBg:      "1E3A8A",  /* Navy primary */
    headerText:    "FFFFFF",
    sectionBg:     "1B365D",  /* Navy secondary */
    sectionText:   "FFFFFF",
    resultBg:      "F0FDFA",  /* Soft green/teal background for primary KPI */
    bodyBg:        "FFFFFF",
    altRowBg:      "F8FAFC",  /* Slate 50 subtle grey for alternating rows */
    borderColor:   "E2E8F0",  /* Slate 200 thin clean borders */
    labelText:     "475569",  /* Slate 600 labels */
    valueText:     "0F172A",  /* Slate 900 values */
    footerText:    "64748B",  /* Slate 500 footnote */
  };

  const FONTS = {
    family: "Calibri",
    titleSize: 18,
    subtitleSize: 10,
    sectionHeaderSize: 11,
    bodySize: 11,
    resultLabelSize: 11,
    resultValueSize: 12,
    footerSize: 9,
  };

  /** Indian Rupee number formats for Excel */
  const INR_FORMAT = '₹#,##,##0';
  const INR_FORMAT_DECIMAL = '₹#,##,##0.00';
  const PERCENT_FORMAT = '0.00"%"';

  /* ── Helpers ────────────────────────────────────────────── */

  /**
   * Applies a thin border to all four sides of a cell using design tokens.
   */
  function thinBorder() {
    const side = { style: "thin", color: { argb: COLORS.borderColor } };
    return { top: side, bottom: side, left: side, right: side };
  }

  /**
   * Applies double-line bottom border and thin top border for totals.
   */
  function totalRowBorder() {
    const thin = { style: "thin", color: { argb: COLORS.borderColor } };
    const double = { style: "double", color: { argb: "94A3B8" } };
    return {
      top: thin,
      bottom: double,
      left: { style: "none" },
      right: { style: "none" }
    };
  }

  /**
   * Creates a fill object for a solid background colour.
   * @param {string} argb - Hex colour without #
   */
  function solidFill(argb) {
    return { type: "pattern", pattern: "solid", fgColor: { argb } };
  }

  /**
   * Returns the current date/time as "DD/MM/YYYY HH:MM".
   */
  function formattedTimestamp() {
    const now = new Date();
    const dd = String(now.getDate()).padStart(2, "0");
    const mm = String(now.getMonth() + 1).padStart(2, "0");
    const yyyy = now.getFullYear();
    const hh = String(now.getHours()).padStart(2, "0");
    const min = String(now.getMinutes()).padStart(2, "0");
    return `${dd}/${mm}/${yyyy} ${hh}:${min}`;
  }

  /**
   * Returns a date string for the filename: YYYY-MM-DD.
   */
  function filenameDateStamp() {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = String(now.getMonth() + 1).padStart(2, "0");
    const dd = String(now.getDate()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  }

  /* ── Sheet 1: EMI Summary ──────────────────────────────── */

  /**
   * Builds the EMI Summary worksheet.
   *
   * @param {ExcelJS.Workbook} workbook
   * @param {{ principal: number, rate: number, tenure: number }} inputs
   * @param {{ emi: number, totalInterest: number, totalPayable: number }} results
   */
  function buildSummarySheet(workbook, inputs, results) {
    const ws = workbook.addWorksheet("EMI Summary", {
      properties: { defaultColWidth: 18 },
      views: [{ showGridLines: true }],
      pageSetup: {
        paperSize: 9, /* A4 */
        orientation: "portrait",
        fitToPage: true,
        margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 },
      },
    });

    /* Column widths */
    ws.columns = [
      { width: 3 },   /* A — gutter */
      { width: 28 },  /* B — Loan Details Label */
      { width: 18 },  /* C — Loan Details Value */
      { width: 5 },   /* D — spacer */
      { width: 28 },  /* E — Metrics Label */
      { width: 18 },  /* F — Metrics Value */
      { width: 3 },   /* G — gutter */
    ];

    /* ─── Row 1: Spacer ─────────────────────────────────── */
    ws.addRow([]);

    /* ─── Row 2: Company Header ─────────────────────────── */
    const brandRow = ws.addRow(["", ""]);
    ws.mergeCells("B2:C2");
    const brandCell = ws.getCell("B2");
    brandCell.alignment = { horizontal: "left", vertical: "middle" };
    brandRow.height = 20;

    /* ─── Row 3: Report Title & Prepared By ─────────────── */
    const titleRow = ws.addRow(["", "LOAN AMORTIZATION REPORT", "", "", "Prepared for: Client Proposal"]);
    ws.mergeCells("B3:D3");
    const titleCell = ws.getCell("B3");
    titleCell.font = {
      name: FONTS.family,
      size: 18,
      bold: true,
      color: { argb: COLORS.headerBg }
    };
    titleCell.alignment = { horizontal: "left", vertical: "middle" };

    const prepCell = ws.getCell("F3");
    prepCell.font = {
      name: FONTS.family,
      size: 9,
      italic: true,
      color: { argb: "64748B" }
    };
    prepCell.alignment = { horizontal: "right", vertical: "middle" };
    titleRow.height = 30;

    /* ─── Row 4: Run Date & Report ID ───────────────────── */
    const metaRow = ws.addRow(["", `Run Date: ${formattedTimestamp()}`, "", "", `Report ID: ALS-${filenameDateStamp()}`]);
    ws.mergeCells("B4:D4");
    const metaCell = ws.getCell("B4");
    metaCell.font = {
      name: FONTS.family,
      size: 9,
      italic: true,
      color: { argb: "64748B" }
    };
    metaCell.alignment = { horizontal: "left", vertical: "middle" };

    const idCell = ws.getCell("F4");
    idCell.font = {
      name: FONTS.family,
      size: 9,
      color: { argb: "64748B" }
    };
    idCell.alignment = { horizontal: "right", vertical: "middle" };
    metaRow.height = 18;

    // Apply header double border to Row 4 (columns B to F)
    const headerBorder = { style: "double", color: { argb: "94A3B8" } };
    ["B", "C", "D", "E", "F"].forEach(col => {
      const c = ws.getCell(`${col}4`);
      c.border = { bottom: headerBorder };
    });

    /* ─── Row 5: Spacer ─────────────────────────────────── */
    const spacerRow = ws.addRow([]);
    spacerRow.height = 16;

    /* ─── Row 6: Section Headers ────────────────────────── */
    const secHeaderRow = ws.addRow(["", "LOAN SPECIFICATIONS", "", "", "KEY FINANCIAL METRICS"]);
    ws.mergeCells("B6:C6");
    ws.mergeCells("E6:F6");

    const specHeader = ws.getCell("B6");
    specHeader.font = { name: FONTS.family, size: 11, bold: true, color: { argb: COLORS.headerText } };
    specHeader.fill = solidFill(COLORS.headerBg);
    specHeader.alignment = { horizontal: "left", vertical: "middle", indent: 1 };
    ws.getCell("C6").fill = solidFill(COLORS.headerBg);

    const metricsHeader = ws.getCell("E6");
    metricsHeader.font = { name: FONTS.family, size: 11, bold: true, color: { argb: COLORS.headerText } };
    metricsHeader.fill = solidFill(COLORS.headerBg);
    metricsHeader.alignment = { horizontal: "left", vertical: "middle", indent: 1 };
    ws.getCell("F6").fill = solidFill(COLORS.headerBg);
    secHeaderRow.height = 28;

    /* ─── Row 7: Principal & EMI ────────────────────────── */
    const r7 = ws.addRow(["", "Principal Amount", inputs.principal, "", "Monthly EMI (Payment)", results.emi]);
    r7.height = 26;

    /* ─── Row 8: Rate & Interest (Formula: F9-C7) ────────── */
    const r8 = ws.addRow(["", "Annual Interest Rate", inputs.rate / 100, "", "Total Interest Charges", { formula: "F9-C7" }]);
    r8.height = 24;

    /* ─── Row 9: Tenure & Total Payable (Formula: F7*C9) ──── */
    const r9 = ws.addRow(["", "Loan Tenure (Months)", inputs.tenure, "", "Total Cost of Loan", { formula: "F7*C9" }]);
    r9.height = 24;

    /* ─── Row 10: Monthly Rate & Ratio (Formula: F8/C7) ──── */
    const r10 = ws.addRow(["", "Monthly Interest Rate", { formula: "C8/12" }, "", "Interest / Principal Ratio", { formula: "F8/C7" }]);
    r10.height = 24;

    /* Apply Cell Styling for Rows 7-10 */
    const border = thinBorder();
    const altFill = solidFill(COLORS.altRowBg);
    const highlightFill = solidFill(COLORS.resultBg);

    // Row 7 (Principal & EMI)
    ws.getCell("B7").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("B7").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("B7").border = border;

    ws.getCell("C7").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("C7").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("C7").numFmt = INR_FORMAT;
    ws.getCell("C7").border = border;

    ws.getCell("E7").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: "0F766E" } };
    ws.getCell("E7").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("E7").fill = highlightFill;
    ws.getCell("E7").border = border;

    ws.getCell("F7").font = { name: FONTS.family, size: 12, bold: true, color: { argb: "0F766E" } };
    ws.getCell("F7").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("F7").numFmt = INR_FORMAT;
    ws.getCell("F7").fill = highlightFill;
    ws.getCell("F7").border = border;

    // Row 8 (Interest Rate & Total Interest)
    ws.getCell("B8").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("B8").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("B8").fill = altFill;
    ws.getCell("B8").border = border;

    ws.getCell("C8").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("C8").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("C8").numFmt = "0.00%";
    ws.getCell("C8").fill = altFill;
    ws.getCell("C8").border = border;

    ws.getCell("E8").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("E8").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("E8").border = border;

    ws.getCell("F8").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("F8").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("F8").numFmt = INR_FORMAT;
    ws.getCell("F8").border = border;

    // Row 9 (Tenure & Total Payable)
    ws.getCell("B9").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("B9").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("B9").border = border;

    ws.getCell("C9").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("C9").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("C9").numFmt = "#,##0";
    ws.getCell("C9").border = border;

    ws.getCell("E9").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("E9").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("E9").fill = altFill;
    ws.getCell("E9").border = border;

    ws.getCell("F9").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("F9").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("F9").numFmt = INR_FORMAT;
    ws.getCell("F9").fill = altFill;
    ws.getCell("F9").border = border;

    // Row 10 (Monthly Rate & Ratio)
    ws.getCell("B10").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("B10").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("B10").fill = altFill;
    ws.getCell("B10").border = border;

    ws.getCell("C10").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("C10").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("C10").numFmt = "0.0000%";
    ws.getCell("C10").fill = altFill;
    ws.getCell("C10").border = border;

    ws.getCell("E10").font = { name: FONTS.family, size: FONTS.bodySize, color: { argb: COLORS.labelText } };
    ws.getCell("E10").alignment = { vertical: "middle", indent: 1 };
    ws.getCell("E10").border = border;

    ws.getCell("F10").font = { name: FONTS.family, size: FONTS.bodySize, bold: true, color: { argb: COLORS.valueText } };
    ws.getCell("F10").alignment = { horizontal: "right", vertical: "middle" };
    ws.getCell("F10").numFmt = "0.00%";
    ws.getCell("F10").border = border;

    /* ─── Row 11: Spacer ────────────────────────────────── */
    const spacerRow2 = ws.addRow([]);
    spacerRow2.height = 16;

    /* ─── Row 12: Notes Header ──────────────────────────── */
    const notesHeaderRow = ws.addRow(["", "REPORT ASSUMPTIONS & DISCLOSURES"]);
    ws.mergeCells("B12:F12");
    const notesHeaderCell = ws.getCell("B12");
    notesHeaderCell.font = { name: FONTS.family, size: 10, bold: true, color: { argb: COLORS.labelText } };
    notesHeaderCell.alignment = { horizontal: "left", vertical: "middle" };
    notesHeaderCell.border = { bottom: { style: "thin", color: { argb: COLORS.borderColor } } };
    notesHeaderRow.height = 22;

    /* ─── Rows 13–15: Notes Details ──────────────────────── */
    const notes = [
      "1. All calculations in this report are for illustrative purposes and do not represent a binding commitment to lend.",
      "2. The Interest-to-Principal ratio quantifies the total cost of financing relative to the principal loan amount.",
      "3. The amortization schedule assumes that all payments are made on time, with no prepayments or late fees."
    ];

    notes.forEach((note, i) => {
      const rowNum = 13 + i;
      const r = ws.addRow(["", note]);
      ws.mergeCells(`B${rowNum}:F${rowNum}`);
      const c = ws.getCell(`B${rowNum}`);
      c.font = { name: FONTS.family, size: 9, italic: true, color: { argb: COLORS.footerText } };
      c.alignment = { horizontal: "left", vertical: "middle" };
      r.height = 18;
    });

    /* Set Print Area */
    ws.pageSetup.printArea = "A1:G15";
  }

  /* ── Sheet 2: Amortization Schedule ─────────────────────── */

  /**
   * Builds the Amortization Schedule worksheet.
   *
   * @param {ExcelJS.Workbook} workbook
   * @param {Array<Object>} schedule - Output from EMICalculator.generateAmortizationSchedule
   * @param {{ principal: number, rate: number, tenure: number }} inputs
   */
  function buildAmortizationSheet(workbook, schedule, inputs) {
    const ws = workbook.addWorksheet("Amortization Schedule", {
      views: [{ showGridLines: true }],
      pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true },
    });

    /* Column widths and configurations */
    const columns = [
      { header: "Month",               key: "month",              width: 12 },
      { header: "Opening Balance",      key: "openingBalance",     width: 22 },
      { header: "Principal Component",  key: "principalComponent", width: 24 },
      { header: "Interest Component",   key: "interestComponent",  width: 24 },
      { header: "EMI",                  key: "emiAmount",          width: 22 },
      { header: "Closing Balance",      key: "closingBalance",     width: 22 },
    ];

    // Metadata Row 1: Report Title
    const titleRow = ws.addRow(["LOAN AMORTIZATION SCHEDULE"]);
    titleRow.height = 28;
    const titleCell = ws.getCell("A1");
    titleCell.font = { name: FONTS.family, size: 16, bold: true, color: { argb: COLORS.headerBg } };
    titleCell.alignment = { vertical: "middle" };

    // Metadata Row 2: Loan Summary
    const paramRow = ws.addRow([
      `Principal: ₹${new Intl.NumberFormat("en-IN").format(inputs.principal)} | Rate: ${inputs.rate}% p.a. | Tenure: ${inputs.tenure} Months`
    ]);
    paramRow.height = 18;
    const paramCell = ws.getCell("A2");
    paramCell.font = { name: FONTS.family, size: 10, italic: true, color: { argb: "64748B" } };
    paramCell.alignment = { vertical: "middle" };

    // Metadata Row 3: Spacer
    const spacerRow = ws.addRow([]);
    spacerRow.height = 10;

    // Row 4: Column Headers
    const headerRow = ws.addRow([
      "Month",
      "Opening Balance",
      "Principal Component",
      "Interest Component",
      "EMI (Monthly Payment)",
      "Closing Balance"
    ]);
    headerRow.height = 28;

    // Style the column headers
    for (let colIdx = 1; colIdx <= 6; colIdx++) {
      const cell = headerRow.getCell(colIdx);
      cell.font = {
        name: FONTS.family,
        size: 11,
        bold: true,
        color: { argb: COLORS.headerText }
      };
      cell.fill = solidFill(COLORS.headerBg);
      cell.alignment = { horizontal: colIdx === 1 ? "center" : "right", vertical: "middle" };
      cell.border = thinBorder();
    }

    // Data rows (Rows 5 to 5 + tenure - 1)
    schedule.forEach((entry, idx) => {
      const row = ws.addRow([
        entry.month,
        entry.openingBalance,
        entry.principalComponent,
        entry.interestComponent,
        entry.emiAmount,
        entry.closingBalance
      ]);
      row.height = 22;

      const isAlt = idx % 2 === 1;
      const border = thinBorder();
      const altFill = solidFill(COLORS.altRowBg);

      for (let colIdx = 1; colIdx <= 6; colIdx++) {
        const cell = row.getCell(colIdx);
        cell.font = { name: FONTS.family, size: 10, color: { argb: COLORS.valueText } };
        cell.border = border;

        if (colIdx === 1) {
          cell.alignment = { horizontal: "center", vertical: "middle" };
          cell.numFmt = "0";
        } else {
          cell.alignment = { horizontal: "right", vertical: "middle" };
          cell.numFmt = INR_FORMAT_DECIMAL;
        }

        if (isAlt) {
          cell.fill = altFill;
        }
      }
    });

    // Totals row at the very bottom (Row N = 5 + schedule.length)
    const totalRowNum = 5 + schedule.length;
    const totalsRow = ws.addRow([
      "Total",
      "", // Opening balance doesn't sum
      { formula: `SUM(C5:C${totalRowNum - 1})` },
      { formula: `SUM(D5:D${totalRowNum - 1})` },
      { formula: `SUM(E5:E${totalRowNum - 1})` },
      "" // Closing balance doesn't sum
    ]);
    totalsRow.height = 26;

    const totalBorder = totalRowBorder();
    for (let colIdx = 1; colIdx <= 6; colIdx++) {
      const cell = totalsRow.getCell(colIdx);
      cell.font = { name: FONTS.family, size: 10, bold: true, color: { argb: COLORS.valueText } };
      cell.border = totalBorder;

      if (colIdx === 1) {
        cell.alignment = { horizontal: "center", vertical: "middle" };
      } else if (colIdx === 3 || colIdx === 4 || colIdx === 5) {
        cell.alignment = { horizontal: "right", vertical: "middle" };
        cell.numFmt = INR_FORMAT_DECIMAL;
      }
    }

    // Set Column Widths
    columns.forEach((col, idx) => {
      const column = ws.getColumn(idx + 1);
      column.width = col.width;
    });

    /* ─── Freeze header and parameters (freeze top 4 rows) ── */
    ws.views = [{ state: "frozen", ySplit: 4, showGridLines: true }];

    /* ─── Auto-filter on all columns (covering header row 4) ─ */
    ws.autoFilter = {
      from: { row: 4, column: 1 },
      to: { row: totalRowNum - 1, column: 6 },
    };
  }

  /* ── Generate & Download ────────────────────────────────── */

  /**
   * Main entry point. Generates the complete workbook and
   * triggers a browser download.
   *
   * @param {{ principal: number, rate: number, tenure: number }} inputs
   * @param {{ emi: number, totalInterest: number, totalPayable: number }} results
   */
  async function generate(inputs, results) {
    const schedule = window.EMICalculator.generateAmortizationSchedule(
      inputs.principal, inputs.rate, inputs.tenure
    );

    /* Create workbook */
    const workbook = new ExcelJS.Workbook();
    workbook.creator = "EMI Calculator";
    workbook.created = new Date();

    /* Build sheets */
    buildSummarySheet(workbook, inputs, results);
    buildAmortizationSheet(workbook, schedule, inputs);

    /* Serialise to buffer → Blob → download */
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });

    const filename = `EMI_Report_${filenameDateStamp()}.xlsx`;

    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = filename;
    document.body.appendChild(link);
    link.click();

    /* Cleanup */
    setTimeout(() => {
      URL.revokeObjectURL(link.href);
      document.body.removeChild(link);
    }, 100);
  }

  /* ── Public API ─────────────────────────────────────────── */

  return { generate };

})();

window.ExcelGenerator = ExcelGenerator;
