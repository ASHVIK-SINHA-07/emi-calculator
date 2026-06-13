/**
 * EMI Calculator — Calculation Module
 * ============================================================
 *
 * Pure calculation logic with zero DOM dependencies.
 * This module is shared by both the UI controller and the
 * Excel report generator.
 *
 * EXPORTS (via window.EMICalculator namespace):
 *   - calculateEMI(principal, annualRate, months)
 *   - generateAmortizationSchedule(principal, annualRate, months)
 *   - formatCurrencyINR(amount)
 *   - getMonthlyRate(annualRate)
 *
 * ============================================================
 */

"use strict";

const EMICalculator = (() => {

  /* ── Constants ──────────────────────────────────────────── */

  const MONTHS_IN_YEAR = 12;
  const PERCENTAGE_DIVISOR = 100;

  /* ── Formatting ─────────────────────────────────────────── */

  /**
   * Formats a number in Indian numbering style with ₹ prefix.
   * Example: 5265000 → "₹52,65,000"
   *
   * @param {number} amount
   * @returns {string}
   */
  function formatCurrencyINR(amount) {
    const formatted = new Intl.NumberFormat("en-IN", {
      maximumFractionDigits: 0,
    }).format(Math.round(amount));

    return `\u20B9${formatted}`;
  }

  /**
   * Converts annual percentage rate to monthly decimal rate.
   *
   * @param {number} annualRate - Annual rate in percent (e.g. 10)
   * @returns {number} Monthly rate as decimal (e.g. 0.008333)
   */
  function getMonthlyRate(annualRate) {
    return annualRate / MONTHS_IN_YEAR / PERCENTAGE_DIVISOR;
  }

  /* ── Core Calculation ───────────────────────────────────── */

  /**
   * Calculates EMI using the standard amortization formula.
   *
   * EMI = P × r × (1 + r)^n / ((1 + r)^n − 1)
   *
   * When rate is zero, falls back to simple division (P / n).
   *
   * @param {number} principal - Loan amount
   * @param {number} annualRate - Annual interest rate in percent
   * @param {number} months - Loan tenure in months
   * @returns {{ emi: number, totalInterest: number, totalPayable: number }}
   */
  function calculateEMI(principal, annualRate, months) {
    const monthlyRate = getMonthlyRate(annualRate);

    let emi;

    if (monthlyRate === 0) {
      emi = principal / months;
    } else {
      const compoundFactor = Math.pow(1 + monthlyRate, months);
      emi = (principal * monthlyRate * compoundFactor) / (compoundFactor - 1);
    }

    const totalPayable = emi * months;
    const totalInterest = totalPayable - principal;

    return {
      emi: Math.round(emi),
      totalInterest: Math.round(totalInterest),
      totalPayable: Math.round(totalPayable),
    };
  }

  /* ── Amortization Schedule ──────────────────────────────── */

  /**
   * Generates a month-by-month amortization schedule.
   *
   * Each row contains:
   *   - month: 1-based month number
   *   - openingBalance: balance at start of month
   *   - emiAmount: fixed EMI payment
   *   - interestComponent: interest portion of EMI
   *   - principalComponent: principal portion of EMI
   *   - closingBalance: balance at end of month
   *
   * @param {number} principal
   * @param {number} annualRate
   * @param {number} months
   * @returns {Array<Object>}
   */
  function generateAmortizationSchedule(principal, annualRate, months) {
    const monthlyRate = getMonthlyRate(annualRate);
    const { emi } = calculateEMI(principal, annualRate, months);

    const schedule = [];
    let balance = principal;

    for (let month = 1; month <= months; month++) {
      const interestComponent = balance * monthlyRate;
      let principalComponent;
      let emiAmount = emi;

      if (month === months) {
        principalComponent = balance;
        emiAmount = principalComponent + interestComponent;
      } else {
        principalComponent = emi - interestComponent;
      }

      const closingBalance = balance - principalComponent;

      schedule.push({
        month,
        openingBalance: Math.round(balance * 100) / 100,
        emiAmount: Math.round(emiAmount * 100) / 100,
        interestComponent: Math.round(interestComponent * 100) / 100,
        principalComponent: Math.round(principalComponent * 100) / 100,
        closingBalance: Math.max(0, Math.round(closingBalance * 100) / 100),
      });

      balance = closingBalance;
    }

    return schedule;
  }

  /* ── Validation ─────────────────────────────────────────── */

  /**
   * Validates raw input values and returns parsed numbers.
   *
   * @param {string} principalStr
   * @param {string} rateStr
   * @param {string} tenureStr
   * @returns {{ valid: boolean, values?: { principal: number, rate: number, tenure: number }, errors?: string[] }}
   */
  function validateInputs(principalStr, rateStr, tenureStr) {
    const errors = [];

    const principal = parseFloat(principalStr);
    const rate = parseFloat(rateStr);
    const tenure = parseInt(tenureStr, 10);

    if (!principalStr || isNaN(principal) || principal <= 0) {
      errors.push("principal");
    }
    if (!rateStr || isNaN(rate) || rate < 0) {
      errors.push("rate");
    }
    if (!tenureStr || isNaN(tenure) || tenure <= 0 || !Number.isInteger(tenure)) {
      errors.push("tenure");
    }

    if (errors.length > 0) {
      return { valid: false, errors };
    }

    return {
      valid: true,
      values: { principal, rate, tenure },
    };
  }

  /* ── Public API ─────────────────────────────────────────── */

  return {
    calculateEMI,
    generateAmortizationSchedule,
    formatCurrencyINR,
    getMonthlyRate,
    validateInputs,
  };

})();

/* Expose globally for other modules */
window.EMICalculator = EMICalculator;
