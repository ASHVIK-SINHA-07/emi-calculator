/**
 * EMI Calculator — UI Controller
 * ============================================================
 *
 * Handles all DOM interactions, event binding, and UI updates.
 * Delegates calculation to EMICalculator and Excel generation
 * to ExcelGenerator.
 *
 * RESPONSIBILITIES
 *   - Read input values from the form
 *   - Set custom validity messages for constraint validation
 *   - Display / hide the results panel
 *   - Format output values using EMICalculator.formatCurrencyINR
 *   - Sync ARIA states for accessibility
 *   - Wire up the "Generate Excel Report" button
 *   - Auto-focus principal field on load
 *
 * ============================================================
 */

"use strict";

const UIController = (() => {

  /* ── DOM References ─────────────────────────────────────── */

  const form           = document.getElementById("emi-form");
  const principalInput = document.getElementById("principal");
  const rateInput      = document.getElementById("rate");
  const tenureInput    = document.getElementById("tenure");
  const resultsPanel   = document.getElementById("results");
  const emiValue       = document.getElementById("emi-value");
  const interestValue  = document.getElementById("interest-value");
  const totalValue     = document.getElementById("total-value");
  const excelBtn       = document.getElementById("btn-excel");

  /* ── State ──────────────────────────────────────────────── */

  /** Stores the last successful calculation for Excel export. */
  let lastInputs = null;
  let lastResults = null;

  /* ── Validation ─────────────────────────────────────────── */

  const VALIDITY_MESSAGES = {
    principal: "Enter a valid amount greater than zero.",
    rate:      "Enter a valid interest rate (0 or above).",
    tenure:    "Enter a whole number of months (1 or more).",
  };

  const INPUT_MAP = {
    principal: principalInput,
    rate: rateInput,
    tenure: tenureInput,
  };

  /**
   * Validates form inputs via EMICalculator.validateInputs
   * and applies custom validity messages to the DOM elements.
   *
   * @returns {{ valid: boolean, values?: Object }}
   */
  function validateForm() {
    const result = window.EMICalculator.validateInputs(
      principalInput.value.trim(),
      rateInput.value.trim(),
      tenureInput.value.trim()
    );

    /* Clear all first */
    Object.values(INPUT_MAP).forEach((el) => el.setCustomValidity(""));

    if (!result.valid) {
      result.errors.forEach((field) => {
        INPUT_MAP[field].setCustomValidity(VALIDITY_MESSAGES[field]);
      });
    }

    return result;
  }

  /* ── Results Display ────────────────────────────────────── */

  function showResults(results) {
    emiValue.textContent      = window.EMICalculator.formatCurrencyINR(results.emi);
    interestValue.textContent = window.EMICalculator.formatCurrencyINR(results.totalInterest);
    totalValue.textContent    = window.EMICalculator.formatCurrencyINR(results.totalPayable);

    resultsPanel.classList.add("results--visible");

    /* Show Excel button */
    excelBtn.classList.add("btn-excel--visible");
  }

  function hideResults() {
    resultsPanel.classList.remove("results--visible");
    excelBtn.classList.remove("btn-excel--visible");
    lastInputs = null;
    lastResults = null;
  }

  /* ── ARIA Sync ──────────────────────────────────────────── */

  function syncAriaInvalid(input) {
    if (!input.checkValidity()) {
      input.setAttribute("aria-invalid", "true");
    } else {
      input.removeAttribute("aria-invalid");
    }
  }

  /* ── Event Handlers ─────────────────────────────────────── */

  function handleFormSubmit(event) {
    event.preventDefault();

    const validation = validateForm();

    if (!validation.valid) {
      form.reportValidity();
      hideResults();
      return;
    }

    const { principal, rate, tenure } = validation.values;
    const results = window.EMICalculator.calculateEMI(principal, rate, tenure);

    lastInputs = { principal, rate, tenure };
    lastResults = results;

    showResults(results);
  }

  async function handleExcelExport() {
    if (!lastInputs || !lastResults) return;

    if (typeof window.ExcelJS === "undefined") {
      alert("The Excel generation library did not load successfully. Please verify your internet connection and reload the page.");
      return;
    }

    const btnTextEl = excelBtn.querySelector(".btn-excel__text");
    const originalText = btnTextEl ? btnTextEl.textContent : "Generate Excel Report";

    /* Visual feedback while generating */
    if (btnTextEl) btnTextEl.textContent = "Generating…";
    excelBtn.disabled = true;

    try {
      await window.ExcelGenerator.generate(lastInputs, lastResults);
    } catch (err) {
      console.error("Excel generation failed:", err);
      alert("Could not generate the report. Please try again.");
    } finally {
      if (btnTextEl) btnTextEl.textContent = originalText;
      excelBtn.disabled = false;
    }
  }

  /* ── Initialisation ─────────────────────────────────────── */

  function init() {
    /* Form submission */
    form.addEventListener("submit", handleFormSubmit);

    /* Clear validity on input change */
    const inputs = [principalInput, rateInput, tenureInput];
    inputs.forEach((input) => {
      input.addEventListener("input", () => {
        input.setCustomValidity("");
        syncAriaInvalid(input);
      });
    });

    /* ARIA sync on blur */
    form.addEventListener(
      "blur",
      (event) => {
        if (event.target.matches(".form-input")) {
          syncAriaInvalid(event.target);
        }
      },
      true
    );

    /* ARIA sync on failed submission */
    form.addEventListener("submit", () => {
      inputs.forEach(syncAriaInvalid);
    });

    /* Excel export button */
    excelBtn.addEventListener("click", handleExcelExport);

    /* Auto-focus principal field */
    principalInput.focus();
  }

  /* ── Public API ─────────────────────────────────────────── */

  return { init };

})();

/* Boot the UI once DOM is ready */
document.addEventListener("DOMContentLoaded", UIController.init);
