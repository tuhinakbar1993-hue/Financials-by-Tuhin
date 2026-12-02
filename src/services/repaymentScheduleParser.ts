import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  AIPeriodWiseScheduleAnalysis,
  AnnualRepaymentSummary,
  FinancialYearEndOption,
  LoanFacilitySchedule,
  LoanUserVerificationOverrides,
  ParsedRepaymentSchedule,
  RepaymentInstallmentRow,
  RepaymentScheduleMetadata,
  RepaymentScheduleMissingField,
} from '../types/financial';
import {
  buildScheduleRowsSignature,
  normalizePeriodFyEnd,
} from './aiSchedulePeriodAnalyzer';

export function normalizeRepaymentInterval(raw?: string): string | undefined {
  const s = (raw || '').trim().toLowerCase();
  if (!s) return undefined;
  if (s.includes('month')) return 'Monthly';
  if (s.includes('quarter')) return 'Quarterly';
  if (s.includes('half') || s.includes('semi')) return 'Half-Yearly';
  if (s.includes('annual') || s.includes('year')) return 'Annually';
  if (s.includes('week')) return 'Weekly';
  return raw?.trim() || undefined;
}

if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
    'pdfjs-dist/legacy/build/pdf.worker.min.mjs',
    import.meta.url
  ).toString();
}

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;

/**
 * Parses numbers including Indian/Bangladeshi lakh/crore grouping ("24,30,778.97"),
 * Western commas ("2,430,778.97"), currency prefixes, and accounting parentheses.
 */
export function parseScheduleNumber(raw: unknown): number {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? r2(raw) : 0;
  }
  const s = String(raw ?? '').trim();
  if (!s || s === '-' || s === '—' || s === '--') return 0;
  const isNeg = (s.startsWith('(') && s.endsWith(')')) || s.startsWith('-');
  const cleaned = s
    .replace(/[()৳$€£,\s]/g, '')
    .replace(/^(BDT|Tk\.?|USD|EUR|GBP|INR|AED)/i, '')
    .replace(/^-/, '');
  if (!cleaned) return 0;
  const num = Number.parseFloat(cleaned);
  if (!Number.isFinite(num)) return 0;
  return r2(isNeg ? -num : num);
}

export function normalizeScheduleFyEnd(financialYearEnd?: string): FinancialYearEndOption {
  return /june|jun|\b06\b/i.test(financialYearEnd || '') ? 'June 30' : 'December 31';
}

export function getPeriodBoundsForFY(
  fy: number,
  financialYearEnd?: string
): { fyStartDateISO: string; fyEndDateISO: string; periodLabel: string } {
  const isJune = /june|jun|\b06\b/i.test(financialYearEnd || '');
  if (isJune) {
    const fyStartDateISO = `${fy - 1}-07-01`;
    const fyEndDateISO = `${fy}-06-30`;
    return {
      fyStartDateISO,
      fyEndDateISO,
      periodLabel: `01.07.${fy - 1} – 30.06.${fy}`,
    };
  }
  const fyStartDateISO = `${fy}-01-01`;
  const fyEndDateISO = `${fy}-12-31`;
  return {
    fyStartDateISO,
    fyEndDateISO,
    periodLabel: `01.01.${fy} – 31.12.${fy}`,
  };
}

/**
 * Determines which Financial Year a date belongs to based on the Entity Profile's
 * Financial Year End string ("June 30" or "December 31", plus optional legacy March/Sept).
 * For June 30: FY Y strictly covers (Y-1)-07-01 through Y-06-30.
 * For December 31: FY Y strictly covers Y-01-01 through Y-12-31.
 */
export function getFinancialYearForDate(dateISO: string, financialYearEnd = 'December 31'): number {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec((dateISO || '').trim());
  if (!m) return new Date().getFullYear();
  const yr = Number(m[1]);
  const mo = Number(m[2]);
  const dy = Number(m[3]);
  if (isNaN(yr) || isNaN(mo) || isNaN(dy)) return new Date().getFullYear();

  const fyLower = (financialYearEnd || 'December 31').toLowerCase();
  let fyEndMonth = 12;
  let fyEndDay = 31;

  if (fyLower.includes('june') || fyLower.includes('jun') || fyLower.includes('/06') || fyLower.includes('-06') || /\b06\b/.test(fyLower)) {
    fyEndMonth = 6;
    fyEndDay = 30;
  } else if (fyLower.includes('march') || fyLower.includes('mar') || fyLower.includes('/03') || fyLower.includes('-03')) {
    fyEndMonth = 3;
    fyEndDay = 31;
  } else if (fyLower.includes('sept') || fyLower.includes('sep') || fyLower.includes('/09') || fyLower.includes('-09')) {
    fyEndMonth = 9;
    fyEndDay = 30;
  }

  if (fyEndMonth === 12) return yr;
  // If date falls strictly after FY end month/day, it belongs to next fiscal year
  if (mo > fyEndMonth || (mo === fyEndMonth && dy > fyEndDay)) {
    return yr + 1;
  }
  return yr;
}

const MONTH_MAP: Record<string, number> = {
  jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3,
  apr: 4, april: 4, may: 5, jun: 6, june: 6,
  jul: 7, july: 7, aug: 8, august: 8, sep: 9, sept: 9, september: 9,
  oct: 10, october: 10, nov: 11, november: 11, dec: 12, december: 12,
};

function isValidYMD(year: number, month: number, day: number): boolean {
  if (year < 1990 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return false;
  const d = new Date(Date.UTC(year, month - 1, day));
  return d.getUTCFullYear() === year && d.getUTCMonth() === month - 1 && d.getUTCDate() === day;
}

function toISO(year: number, month: number, day: number): string {
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

/**
 * Infers DD/MM/YYYY vs MM/DD/YYYY across all slash/dash dates in a schedule,
 * evaluating both out-of-range tokens (>12) and monotonic sequence progression (~30d monthly steps).
 */
export function detectSlashDateFormat(
  rawDates: string[],
  intervalHint?: string
): 'DD/MM/YYYY' | 'MM/DD/YYYY' | 'YYYY-MM-DD' {
  const slashTokens: { a: number; b: number; y: number }[] = [];
  let hasISO = false;

  for (const raw of rawDates) {
    const s = raw.trim();
    const isoM = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    if (isoM) {
      hasISO = true;
      continue;
    }
    const sm = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
    if (sm) {
      const a = Number(sm[1]);
      const b = Number(sm[2]);
      let y = Number(sm[3]);
      if (y < 100) y += 2000;
      slashTokens.push({ a, b, y });
    }
  }

  if (hasISO && slashTokens.length === 0) return 'YYYY-MM-DD';
  if (slashTokens.length === 0) return 'DD/MM/YYYY';

  // Hard constraint: if any a > 12 => must be DD/MM/YYYY; if any b > 12 => must be MM/DD/YYYY
  const aExceeds12 = slashTokens.some(t => t.a > 12);
  const bExceeds12 = slashTokens.some(t => t.b > 12);
  if (aExceeds12 && !bExceeds12) return 'DD/MM/YYYY';
  if (bExceeds12 && !aExceeds12) return 'MM/DD/YYYY';

  // Score sequential monotonicity & expected interval spacing
  const scoreInterpretation = (isDMY: boolean): number => {
    const timestamps: number[] = [];
    for (const t of slashTokens) {
      const day = isDMY ? t.a : t.b;
      const month = isDMY ? t.b : t.a;
      if (!isValidYMD(t.y, month, day)) return -1e9;
      timestamps.push(Date.UTC(t.y, month - 1, day));
    }
    if (timestamps.length < 2) return 0;

    let score = 0;
    const isWeekly = /week/i.test(intervalHint || '');
    const isQuarterly = /quarter/i.test(intervalHint || '');
    const isHalfYearly = /half[\s-]*year|semi[\s-]*annual|bi[\s-]*annual/i.test(intervalHint || '');
    const isYearly = !isHalfYearly && /year|annual/i.test(intervalHint || '');

    for (let i = 1; i < timestamps.length; i++) {
      const diffDays = (timestamps[i] - timestamps[i - 1]) / (1000 * 60 * 60 * 24);
      if (diffDays > 0) score += 2;
      else if (diffDays < 0) score -= 5;

      if (isWeekly) {
        if (diffDays >= 5 && diffDays <= 9) score += 3;
      } else if (isQuarterly) {
        if (diffDays >= 80 && diffDays <= 100) score += 3;
      } else if (isHalfYearly) {
        if (diffDays >= 170 && diffDays <= 195) score += 4;
      } else if (isYearly) {
        if (diffDays >= 350 && diffDays <= 380) score += 3;
      } else {
        // Default monthly check (~28-31 days)
        if (diffDays >= 26 && diffDays <= 33) score += 4;
        else if (diffDays >= 1 && diffDays <= 5) score -= 2;
      }
    }
    return score;
  };

  const dmyScore = scoreInterpretation(true);
  const mdyScore = scoreInterpretation(false);
  return dmyScore >= mdyScore ? 'DD/MM/YYYY' : 'MM/DD/YYYY';
}

export function parseScheduleDate(
  raw: unknown,
  preferredFormat: 'DD/MM/YYYY' | 'MM/DD/YYYY' | 'YYYY-MM-DD' | 'EXCEL_SERIAL' = 'DD/MM/YYYY'
): string | null {
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return toISO(raw.getFullYear(), raw.getMonth() + 1, raw.getDate());
  }
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 20000 && raw < 90000) {
    // Excel serial date (epoch Dec 30, 1899)
    const utcDays = Math.floor(raw - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!isNaN(d.getTime())) {
      return toISO(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
  }

  const s = String(raw ?? '').trim();
  if (!s) return null;

  // YYYY-MM-DD
  const isoM = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (isoM) {
    const [, y, m, d] = isoM.map(Number);
    return isValidYMD(y, m, d) ? toISO(y, m, d) : null;
  }

  // DD-MMM-YYYY or DD MMM YYYY
  const namedM = s.match(/^(\d{1,2})[-\s/]([A-Za-z]{3,9})[-\s/,]+(\d{2,4})$/);
  if (namedM) {
    const day = Number(namedM[1]);
    const month = MONTH_MAP[namedM[2].toLowerCase()];
    let year = Number(namedM[3]);
    if (year < 100) year += 2000;
    if (month && isValidYMD(year, month, day)) return toISO(year, month, day);
  }

  // DD/MM/YYYY or MM/DD/YYYY
  const sm = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
  if (sm) {
    const a = Number(sm[1]);
    const b = Number(sm[2]);
    let year = Number(sm[3]);
    if (year < 100) year += 2000;

    if (preferredFormat === 'MM/DD/YYYY') {
      if (isValidYMD(year, a, b)) return toISO(year, a, b);
      if (isValidYMD(year, b, a)) return toISO(year, b, a);
    } else {
      if (isValidYMD(year, b, a)) return toISO(year, b, a);
      if (isValidYMD(year, a, b)) return toISO(year, a, b);
    }
  }

  return null;
}

export interface RebuildScheduleOptions {
  recalculateRunningBalances?: boolean;
  recalculateRowTotals?: boolean;
  includePreEffectiveRows?: boolean;
  existingAiPeriodAnalysis?: AIPeriodWiseScheduleAnalysis;
}

function isoDayDiff(startISO: string, endISO: string): number {
  const [sy, sm, sd] = startISO.split('-').map(Number);
  const [ey, em, ed] = endISO.split('-').map(Number);
  if ([sy, sm, sd, ey, em, ed].some(isNaN)) return 0;
  const ms = Date.UTC(ey, em - 1, ed) - Date.UTC(sy, sm - 1, sd);
  return Math.round(ms / 86400000);
}

export function inferScheduleAnnualInterestRatePct(
  rows: RepaymentInstallmentRow[],
  openingPrincipal: number,
  interval?: string,
  effectiveDateISO?: string
): { impliedAnnualProfitRatePct?: number; interestBasisDetected?: 'Actual/360' | 'Actual/365' | 'Periodic' } {
  const repRows = rows.filter(r => !r.isDisbursement && !r.isPreEffectiveDate);
  if (repRows.length === 0) return {};

  const normInterval = normalizeRepaymentInterval(interval);
  const periodsPerYear =
    normInterval === 'Quarterly'
      ? 4
      : normInterval === 'Half-Yearly'
      ? 2
      : normInterval === 'Yearly'
      ? 1
      : 12;

  const disbRow = rows.find(r => r.isDisbursement);
  let prevBal = disbRow && disbRow.balance > 0 ? disbRow.balance : openingPrincipal;
  let prevDate = disbRow?.emiDateISO || effectiveDateISO || '';

  const samples: { openBal: number; profit: number; days: number }[] = [];
  for (const r of repRows) {
    const openBal = prevBal > 0 ? prevBal : r2(r.balance + r.instPrincipal);
    const days = prevDate && r.emiDateISO ? isoDayDiff(prevDate, r.emiDateISO) : 0;
    if (openBal > 10 && r.instProfit > 0) {
      samples.push({ openBal, profit: r.instProfit, days });
    }
    prevBal = r.balance > 0 ? r.balance : Math.max(0, r2(openBal - r.instPrincipal));
    prevDate = r.emiDateISO;
  }

  if (samples.length === 0) return {};

  // Exclude first row if gestation/broken stub (>45 days for Monthly) when enough regular rows exist
  const regularSamples =
    samples.length >= 4
      ? samples.filter((s, idx) => idx > 0 && idx < samples.length - 1 && (s.days === 0 || (s.days >= 15 && s.days <= 380)))
      : samples.filter(s => s.days === 0 || (s.days >= 15 && s.days <= 380));
  const activeSamples = regularSamples.length > 0 ? regularSamples : samples;

  const evalBasis = (
    basis: 'Actual/360' | 'Actual/365' | 'Periodic',
    rates: number[]
  ): { basis: 'Actual/360' | 'Actual/365' | 'Periodic'; mean: number; cv: number } | null => {
    const clean = rates.filter(r => Number.isFinite(r) && r > 0.05 && r <= 45);
    if (clean.length === 0) return null;
    const mean = clean.reduce((a, b) => a + b, 0) / clean.length;
    if (mean <= 0) return null;
    const maxRelDev = Math.max(...clean.map(v => Math.abs(v - mean) / mean));
    return { basis, mean, cv: maxRelDev };
  };

  const candidates: { basis: 'Actual/360' | 'Actual/365' | 'Periodic'; mean: number; cv: number }[] = [];
  const daySamples = activeSamples.filter(s => s.days > 0);
  if (daySamples.length > 0) {
    const r360 = evalBasis(
      'Actual/360',
      daySamples.map(s => (s.profit / s.openBal) * (360 / s.days) * 100)
    );
    if (r360) candidates.push(r360);
    const r365 = evalBasis(
      'Actual/365',
      daySamples.map(s => (s.profit / s.openBal) * (365 / s.days) * 100)
    );
    if (r365) candidates.push(r365);
  }
  const rPeriodic = evalBasis(
    'Periodic',
    activeSamples.map(s => (s.profit / s.openBal) * periodsPerYear * 100)
  );
  if (rPeriodic) candidates.push(rPeriodic);

  if (candidates.length === 0) return {};
  const cleanlinessScore = (rate: number) => {
    const distQuarter = Math.abs(rate - Math.round(rate * 4) / 4);
    const distFifth = Math.abs(rate - Math.round(rate * 20) / 20);
    return distQuarter * 2 + distFifth;
  };
  candidates.sort((a, b) => {
    if (Math.abs(a.cv - b.cv) > 0.002) return a.cv - b.cv;
    const cleanDiff = cleanlinessScore(a.mean) - cleanlinessScore(b.mean);
    if (Math.abs(cleanDiff) > 0.01) return cleanDiff;
    return a.cv - b.cv;
  });
  const best = candidates[0];
  if (best.cv > 0.12 && activeSamples.length >= 3) {
    return {};
  }
  return {
    impliedAnnualProfitRatePct: r2(best.mean),
    interestBasisDetected: best.basis,
  };
}

function resolveOpeningPrincipalFromMeta(
  meta: Partial<RepaymentScheduleMetadata>,
  disbRow: RepaymentInstallmentRow | undefined,
  rawTotalPrincipal: number
): number {
  return r2(
    (meta.rescheduledPrincipal && meta.rescheduledPrincipal > 0 ? meta.rescheduledPrincipal : 0) ||
      (meta.investmentMade && meta.investmentMade > 0 ? meta.investmentMade : 0) ||
      (meta.openingOutstandingPrincipal && meta.openingOutstandingPrincipal > 0 ? meta.openingOutstandingPrincipal : 0) ||
      (disbRow && disbRow.balance > 0 ? disbRow.balance : 0) ||
      rawTotalPrincipal
  );
}

function detectMissingOrAmbiguousScheduleFields(
  meta: RepaymentScheduleMetadata,
  rows: RepaymentInstallmentRow[],
  effectiveDateISO: string | undefined,
  grandTotalPrincipal: number,
  disbRow: RepaymentInstallmentRow | undefined
): RepaymentScheduleMissingField[] {
  const issues: RepaymentScheduleMissingField[] = [];
  const repRows = rows.filter(r => !r.isDisbursement);

  const rawDisb = meta.effectiveDate || meta.disbursementDate || disbRow?.emiDateRaw;
  if (!rawDisb || !effectiveDateISO) {
    issues.push({
      key: 'disbursementDate',
      label: 'Disbursement / Effective Date',
      severity: rawDisb && !effectiveDateISO ? 'ambiguous' : 'missing',
      message: rawDisb
        ? `Disbursement / effective date "${rawDisb}" could not be parsed cleanly. Please enter a valid date (DD/MM/YYYY or YYYY-MM-DD).`
        : 'Loan disbursement / rescheduling effective date is missing from the schedule. Enter the exact date to anchor the transition financial year without fabrication.',
      extractedValue: rawDisb,
      suggestedFix: 'Specify effective/disbursement date manually (e.g. 01/01/2026).',
    });
  }

  const explicitPrincipalProvided = Boolean(
    (meta.rescheduledPrincipal && meta.rescheduledPrincipal > 0) ||
      (meta.investmentMade && meta.investmentMade > 0) ||
      (meta.openingOutstandingPrincipal && meta.openingOutstandingPrincipal > 0) ||
      (disbRow && disbRow.balance > 0)
  );
  if (!explicitPrincipalProvided) {
    issues.push({
      key: 'investmentMade',
      label: 'Rescheduled / Opening Principal',
      severity: repRows.length > 0 ? 'ambiguous' : 'missing',
      message:
        repRows.length > 0
          ? `Schedule did not explicitly state the Opening/Rescheduled Principal; temporary sum of scheduled principal installments (${grandTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) is shown pending confirmation.`
          : 'Original/rescheduled loan principal is missing from the schedule.',
      extractedValue: grandTotalPrincipal > 0 ? grandTotalPrincipal : undefined,
      suggestedFix: 'Enter the exact Opening Outstanding Principal / Rescheduled Principal from the sanction letter.',
    });
  }

  if (!meta.firstInstallmentDate && repRows.length === 0) {
    issues.push({
      key: 'firstInstallmentDate',
      label: 'Repayment Commencement Date',
      severity: 'missing',
      message: 'First installment / repayment commencement date is missing.',
      suggestedFix: 'Confirm first repayment installment date.',
    });
  }

  if (!meta.expiryDate && repRows.length === 0) {
    issues.push({
      key: 'expiryDate',
      label: 'Final Maturity / Expiry Date',
      severity: 'missing',
      message: 'Final repayment / maturity date is missing.',
      suggestedFix: 'Confirm final loan maturity date.',
    });
  }

  if (!normalizeRepaymentInterval(meta.interval)) {
    issues.push({
      key: 'interval',
      label: 'Installment Frequency',
      severity: 'missing',
      message: 'Installment frequency (Monthly / Quarterly / Half-Yearly / Annually) was not stated in the schedule header.',
      extractedValue: meta.interval,
      suggestedFix: 'Select Monthly, Quarterly, Half-Yearly, or Annually.',
    });
  }

  if (repRows.length === 0 || grandTotalPrincipal <= 0) {
    issues.push({
      key: 'principalSchedule',
      label: 'Scheduled Principal Repayments',
      severity: 'missing',
      message: 'No positive scheduled Inst. Principal rows were extracted from the schedule.',
      suggestedFix: 'Verify column headers (EMI Date, Inst. Principal, Inst. Profit) or re-upload.',
    });
  } else if (meta.statedTotalPrincipal !== undefined && meta.statedTotalPrincipal > 0 && Math.abs(grandTotalPrincipal - meta.statedTotalPrincipal) > 1.0) {
    issues.push({
      key: 'principalSchedule',
      label: 'Stated vs. Extracted Principal Total',
      severity: 'ambiguous',
      message: `Sum of extracted Inst. Principal (${grandTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) differs from stated Schedule Total (${meta.statedTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}).`,
      extractedValue: grandTotalPrincipal,
      suggestedFix: 'Verify individual installment rows or missing pages.',
    });
  }

  return issues;
}

/**
 * Computes annual summaries, running balances, and metadata checks for a single facility slice.
 */
function buildSingleFacilitySchedule(
  facilityId: string,
  facilityName: string,
  facilityRows: RepaymentInstallmentRow[],
  facilityMeta: RepaymentScheduleMetadata,
  financialYearEnd: string,
  selectedModelYears: number[],
  effectiveFmt: 'DD/MM/YYYY' | 'MM/DD/YYYY',
  options?: RebuildScheduleOptions
): {
  facility: LoanFacilitySchedule;
  normalizedRows: RepaymentInstallmentRow[];
  balanceDiscrepancyCount: number;
  rowTotalDiscrepancyCount: number;
} {
  const hasAnyUploadedBalance = facilityRows.some(r => !r.isDisbursement && r.balance > 0);
  const shouldRecalcBalances = Boolean(options?.recalculateRunningBalances) || !hasAnyUploadedBalance;
  const shouldRecalcRowTotals = Boolean(options?.recalculateRowTotals);
  const includePreEffective = Boolean(options?.includePreEffectiveRows);

  const disbRowCandidate = facilityRows.find(r => r.isDisbursement);
  const effectiveDateRawCandidate =
    facilityMeta.effectiveDate || facilityMeta.disbursementDate || disbRowCandidate?.emiDateRaw;
  const effectiveDateISO =
    facilityMeta.effectiveDateISO ||
    (effectiveDateRawCandidate ? parseScheduleDate(effectiveDateRawCandidate, effectiveFmt) || undefined : undefined) ||
    disbRowCandidate?.emiDateISO;

  const mappedRows: RepaymentInstallmentRow[] = facilityRows.map((row, idx) => {
    let iso = row.emiDateISO;
    if (row.emiDateRaw && (effectiveFmt === 'DD/MM/YYYY' || effectiveFmt === 'MM/DD/YYYY')) {
      const reparsed = parseScheduleDate(row.emiDateRaw, effectiveFmt);
      if (reparsed && facilityMeta.parserMethod !== 'ababil-reference' && facilityMeta.parserMethod !== 'generated') {
        iso = reparsed;
      }
    }
    const fy = getFinancialYearForDate(iso, financialYearEnd);
    const instPrincipal = r2(Math.max(0, row.instPrincipal));
    const instProfit = r2(Math.max(0, row.instProfit));
    const gestationPayment = r2(Math.max(0, row.gestationPayment || 0));
    const overdueGestation = r2(Math.max(0, row.overdueGestation || 0));
    const overdueProfit = r2(Math.max(0, row.overdueProfit || 0));
    const computedRowTotal = row.isDisbursement
      ? 0
      : r2(instPrincipal + instProfit + gestationPayment + overdueGestation + overdueProfit);
    const totalInstallment =
      shouldRecalcRowTotals || (!row.isDisbursement && row.totalInstallment <= 0)
        ? computedRowTotal
        : r2(row.totalInstallment);
    const isPreEffectiveDate = Boolean(
      !row.isDisbursement && effectiveDateISO && iso && iso < effectiveDateISO
    );

    return {
      ...row,
      facilityId,
      facilityName,
      installmentNo: row.isDisbursement ? 0 : row.installmentNo || idx + 1,
      emiDateISO: iso,
      financialYear: fy,
      instPrincipal,
      instProfit,
      gestationPayment,
      overdueGestation,
      overdueProfit,
      totalInstallment,
      isPreEffectiveDate,
    };
  });

  mappedRows.sort((a, b) => {
    if (a.emiDateISO !== b.emiDateISO) return a.emiDateISO.localeCompare(b.emiDateISO);
    if (a.isDisbursement && !b.isDisbursement) return -1;
    if (!a.isDisbursement && b.isDisbursement) return 1;
    return a.installmentNo - b.installmentNo;
  });

  const disbRow = mappedRows.find(r => r.isDisbursement);
  const effectiveActiveRows = mappedRows.filter(
    r => !r.isDisbursement && (includePreEffective || !r.isPreEffectiveDate)
  );
  const rawTotalPrincipal = r2(effectiveActiveRows.reduce((s, r) => s + r.instPrincipal, 0));
  const firstIncludedRepRow = effectiveActiveRows[0];
  const isCapitalizedAboveInvestment = Boolean(
    !facilityMeta.rescheduledPrincipal &&
      facilityMeta.investmentMade &&
      facilityMeta.investmentMade > 0 &&
      rawTotalPrincipal > facilityMeta.investmentMade * 1.0001 &&
      firstIncludedRepRow &&
      firstIncludedRepRow.balance > 0 &&
      Math.abs((firstIncludedRepRow.balance + firstIncludedRepRow.instPrincipal) - rawTotalPrincipal) <= 2.0
  );
  const openingPrincipal = isCapitalizedAboveInvestment
    ? rawTotalPrincipal
    : resolveOpeningPrincipalFromMeta(facilityMeta, disbRow, rawTotalPrincipal);

  let runningBalance = openingPrincipal;
  let repCounter = 0;
  let balanceDiscrepancyCount = 0;
  let rowTotalDiscrepancyCount = 0;

  const normalizedRows = mappedRows.map(row => {
    if (row.isDisbursement) {
      const disbBal = isCapitalizedAboveInvestment
        ? r2(row.balance > 0 ? row.balance : facilityMeta.investmentMade!)
        : shouldRecalcBalances
          ? openingPrincipal
          : row.balance > 0
            ? r2(row.balance)
            : openingPrincipal;
      runningBalance = isCapitalizedAboveInvestment ? openingPrincipal : disbBal;
      return {
        ...row,
        installmentNo: 0,
        instPrincipal: 0,
        instProfit: 0,
        gestationPayment: 0,
        overdueGestation: 0,
        overdueProfit: 0,
        balance: disbBal,
        totalInstallment: 0,
      };
    }

    repCounter += 1;
    const isExcludedPreEffective = !includePreEffective && Boolean(row.isPreEffectiveDate);
    if (isExcludedPreEffective) {
      return {
        ...row,
        installmentNo: repCounter,
      };
    }

    const expectedBal = r2(Math.max(0, runningBalance - row.instPrincipal));
    const finalBal = shouldRecalcBalances ? expectedBal : r2(row.balance);
    if (!shouldRecalcBalances && Math.abs(expectedBal - row.balance) > 1.0) {
      balanceDiscrepancyCount += 1;
    }
    const expectedRowTot = r2(
      row.instPrincipal + row.instProfit + row.gestationPayment + row.overdueGestation + row.overdueProfit
    );
    if (!shouldRecalcRowTotals && row.totalInstallment > 0 && Math.abs(expectedRowTot - row.totalInstallment) > 1.0) {
      rowTotalDiscrepancyCount += 1;
    }
    runningBalance = expectedBal;

    return {
      ...row,
      installmentNo: repCounter,
      balance: finalBal,
    };
  });

  const selectedSet = new Set(selectedModelYears);
  const byYear = new Map<number, AnnualRepaymentSummary>();

  for (const row of normalizedRows) {
    if (!row.isDisbursement && row.isPreEffectiveDate && !includePreEffective) {
      continue;
    }
    const isoDateOnly = (row.emiDateISO || '').trim().slice(0, 10);
    const bounds = getPeriodBoundsForFY(row.financialYear, financialYearEnd);
    if (isoDateOnly && /^\d{4}-\d{2}-\d{2}$/.test(isoDateOnly)) {
      if (isoDateOnly < bounds.fyStartDateISO || isoDateOnly > bounds.fyEndDateISO) {
        continue;
      }
    }
    const existing = byYear.get(row.financialYear) || {
      financialYear: row.financialYear,
      fyStartDateISO: bounds.fyStartDateISO,
      fyEndDateISO: bounds.fyEndDateISO,
      periodLabel: bounds.periodLabel,
      installmentCount: 0,
      totalPrincipal: 0,
      totalProfit: 0,
      totalGestationPayment: 0,
      totalOverdueGestation: 0,
      totalOverdueProfit: 0,
      totalDebtService: 0,
      disbursementAmount: 0,
      closingBalance: 0,
      isSelectedInModel: selectedSet.has(row.financialYear),
    };

    if (row.isDisbursement) {
      existing.disbursementAmount = r2(
        existing.disbursementAmount + (row.balance > 0 ? row.balance : facilityMeta.investmentMade || openingPrincipal)
      );
      if (existing.closingBalance === 0 && row.balance > 0) {
        existing.closingBalance = r2(row.balance);
      }
    } else {
      existing.installmentCount += 1;
      existing.totalPrincipal = r2(existing.totalPrincipal + row.instPrincipal);
      existing.totalProfit = r2(existing.totalProfit + row.instProfit);
      existing.totalGestationPayment = r2((existing.totalGestationPayment || 0) + row.gestationPayment);
      existing.totalOverdueGestation = r2((existing.totalOverdueGestation || 0) + row.overdueGestation);
      existing.totalOverdueProfit = r2((existing.totalOverdueProfit || 0) + row.overdueProfit);
      existing.totalDebtService = r2(
        existing.totalPrincipal +
          existing.totalProfit +
          (existing.totalGestationPayment || 0) +
          (existing.totalOverdueGestation || 0) +
          (existing.totalOverdueProfit || 0)
      );
      existing.closingBalance = r2(row.balance);
    }

    byYear.set(row.financialYear, existing);
  }

  if ((facilityMeta.rescheduledPrincipal || facilityMeta.investmentMade || facilityMeta.openingOutstandingPrincipal || openingPrincipal || 0) > 0) {
    const disbAmt = r2(
      isCapitalizedAboveInvestment
        ? facilityMeta.investmentMade!
        : facilityMeta.openingOutstandingPrincipal &&
            facilityMeta.rescheduledPrincipal &&
            facilityMeta.openingOutstandingPrincipal < facilityMeta.rescheduledPrincipal
          ? facilityMeta.openingOutstandingPrincipal
          : (facilityMeta.investmentMade || facilityMeta.rescheduledPrincipal || openingPrincipal)
    );
    const hasDisbAmount = Array.from(byYear.values()).some(s => s.disbursementAmount > 0);
    if (!hasDisbAmount && disbAmt > 0) {
      const firstYear = effectiveDateISO
        ? getFinancialYearForDate(effectiveDateISO, financialYearEnd)
        : normalizedRows[0]?.financialYear ?? new Date().getFullYear();
      const firstBounds = getPeriodBoundsForFY(firstYear, financialYearEnd);
      const entry = byYear.get(firstYear);
      if (entry) {
        entry.disbursementAmount = disbAmt;
      } else {
        byYear.set(firstYear, {
          financialYear: firstYear,
          fyStartDateISO: firstBounds.fyStartDateISO,
          fyEndDateISO: firstBounds.fyEndDateISO,
          periodLabel: firstBounds.periodLabel,
          installmentCount: 0,
          totalPrincipal: 0,
          totalProfit: 0,
          totalGestationPayment: 0,
          totalOverdueGestation: 0,
          totalOverdueProfit: 0,
          totalDebtService: 0,
          disbursementAmount: disbAmt,
          closingBalance: disbAmt,
          isSelectedInModel: selectedSet.has(firstYear),
        });
      }
    }
  }

  const annualSummaries = Array.from(byYear.values()).sort((a, b) => a.financialYear - b.financialYear);
  const includedRepRows = normalizedRows.filter(
    r => !r.isDisbursement && (includePreEffective || !r.isPreEffectiveDate)
  );
  const preEffectiveDateRowsCount = normalizedRows.filter(r => !r.isDisbursement && r.isPreEffectiveDate).length;

  const grandTotalPrincipal = r2(includedRepRows.reduce((s, r) => s + r.instPrincipal, 0));
  const grandTotalProfit = r2(includedRepRows.reduce((s, r) => s + r.instProfit, 0));
  const grandTotalGestationPayment = r2(includedRepRows.reduce((s, r) => s + r.gestationPayment, 0));
  const grandTotalOverdueGestation = r2(includedRepRows.reduce((s, r) => s + r.overdueGestation, 0));
  const grandTotalOverdueProfit = r2(includedRepRows.reduce((s, r) => s + r.overdueProfit, 0));
  const grandTotalDebtService = r2(
    grandTotalPrincipal +
      grandTotalProfit +
      grandTotalGestationPayment +
      grandTotalOverdueGestation +
      grandTotalOverdueProfit
  );

  const lastActiveRow = includedRepRows.length > 0 ? includedRepRows[includedRepRows.length - 1] : disbRow;
  const closingBalance = lastActiveRow ? r2(lastActiveRow.balance) : openingPrincipal;
  const normalizedInterval = normalizeRepaymentInterval(facilityMeta.interval);
  const inferredRate = inferScheduleAnnualInterestRatePct(
    normalizedRows,
    openingPrincipal,
    normalizedInterval || facilityMeta.interval,
    effectiveDateISO
  );

  const enrichedMeta: RepaymentScheduleMetadata = {
    ...facilityMeta,
    facilityId,
    facilityName,
    interval: normalizedInterval || facilityMeta.interval,
    rescheduledPrincipal: isCapitalizedAboveInvestment
      ? openingPrincipal
      : facilityMeta.rescheduledPrincipal ?? facilityMeta.investmentMade ?? openingPrincipal,
    investmentMade: facilityMeta.investmentMade ?? facilityMeta.rescheduledPrincipal ?? openingPrincipal,
    openingOutstandingPrincipal: isCapitalizedAboveInvestment
      ? facilityMeta.openingOutstandingPrincipal ?? facilityMeta.investmentMade
      : facilityMeta.openingOutstandingPrincipal ?? (disbRow && disbRow.balance > 0 ? disbRow.balance : undefined),
    effectiveDate: facilityMeta.effectiveDate ?? facilityMeta.disbursementDate ?? disbRow?.emiDateRaw,
    effectiveDateISO,
    disbursementDate: facilityMeta.disbursementDate ?? facilityMeta.effectiveDate ?? disbRow?.emiDateRaw,
    firstInstallmentDate:
      facilityMeta.firstInstallmentDate ??
      (includedRepRows.length > 0 ? includedRepRows[0].emiDateRaw : undefined),
    expiryDate:
      facilityMeta.expiryDate ??
      (includedRepRows.length > 0 ? includedRepRows[includedRepRows.length - 1].emiDateRaw : undefined),
    numberOfInstallments: facilityMeta.numberOfInstallments ?? includedRepRows.length,
    gestationPeriod: facilityMeta.gestationPeriod ?? '0 Days',
    lastInstallmentMinimized: facilityMeta.lastInstallmentMinimized ?? 'No',
    annualProfitRatePct: facilityMeta.annualProfitRatePct,
    impliedAnnualProfitRatePct: inferredRate.impliedAnnualProfitRatePct,
    interestBasisDetected: inferredRate.interestBasisDetected,
    dateFormatDetected: effectiveFmt,
  };

  const missingOrAmbiguousFields = detectMissingOrAmbiguousScheduleFields(
    enrichedMeta,
    normalizedRows,
    effectiveDateISO,
    grandTotalPrincipal,
    disbRow
  );

  return {
    facility: {
      facilityId,
      facilityName,
      metadata: enrichedMeta,
      rows: normalizedRows,
      annualSummaries,
      grandTotalPrincipal,
      grandTotalProfit,
      grandTotalDebtService,
      openingPrincipal,
      closingBalance,
      effectiveDateISO,
      effectiveFinancialYear: effectiveDateISO ? getFinancialYearForDate(effectiveDateISO, financialYearEnd) : undefined,
      preEffectiveDateRowsCount,
      missingOrAmbiguousFields,
    },
    normalizedRows,
    balanceDiscrepancyCount,
    rowTotalDiscrepancyCount,
  };
}

/**
 * Rebuilds year-wise Principal (`Repayment from Borrowings`) and Profit (`Finance Cost`)
 * summaries, auto-computes running balances & row totals when needed/requested,
 * handles multi-facility grouping & consolidation, and runs structural & mathematical validation checks.
 */
export function rebuildScheduleSummaries(
  rows: RepaymentInstallmentRow[],
  metadata: RepaymentScheduleMetadata,
  financialYearEnd: string,
  selectedModelYears: number[],
  dateFormatOverride?: 'DD/MM/YYYY' | 'MM/DD/YYYY',
  options?: RebuildScheduleOptions
): ParsedRepaymentSchedule {
  const effectiveFmt = dateFormatOverride || (metadata.dateFormatDetected === 'MM/DD/YYYY' ? 'MM/DD/YYYY' : 'DD/MM/YYYY');
  const includePreEffective = Boolean(options?.includePreEffectiveRows);

  // Partition rows by facilityId (preserving deterministic order of appearance)
  const facilityOrder: string[] = [];
  const rowsByFacility = new Map<string, { name: string; rows: RepaymentInstallmentRow[] }>();

  for (const r of rows) {
    const fId = r.facilityId || metadata.facilityId || 'facility_1';
    const fName = r.facilityName || metadata.facilityName || 'Primary Facility';
    if (!rowsByFacility.has(fId)) {
      facilityOrder.push(fId);
      rowsByFacility.set(fId, { name: fName, rows: [] });
    }
    rowsByFacility.get(fId)!.rows.push(r);
  }

  if (facilityOrder.length === 0) {
    facilityOrder.push(metadata.facilityId || 'facility_1');
    rowsByFacility.set(facilityOrder[0], {
      name: metadata.facilityName || 'Primary Facility',
      rows: [],
    });
  }

  const facilityResults = facilityOrder.map((fId, idx) => {
    const group = rowsByFacility.get(fId)!;
    const isSingle = facilityOrder.length === 1;
    const fMeta: RepaymentScheduleMetadata = isSingle
      ? metadata
      : {
          ...metadata,
          facilityId: fId,
          facilityName: group.name,
          // Avoid leaking overall consolidated stated totals onto individual facility slices
          statedTotalPrincipal: undefined,
          statedTotalProfit: undefined,
          rescheduledPrincipal: undefined,
          openingOutstandingPrincipal: undefined,
          investmentMade: undefined,
        };
    return buildSingleFacilitySchedule(
      fId,
      group.name,
      group.rows,
      fMeta,
      financialYearEnd,
      selectedModelYears,
      effectiveFmt,
      options
    );
  });

  const facilities: LoanFacilitySchedule[] = facilityResults.map(fr => fr.facility);
  const allNormalizedRows: RepaymentInstallmentRow[] = facilityResults
    .flatMap(fr => fr.normalizedRows)
    .sort((a, b) => {
      if (a.emiDateISO !== b.emiDateISO) return a.emiDateISO.localeCompare(b.emiDateISO);
      if (a.isDisbursement && !b.isDisbursement) return -1;
      if (!a.isDisbursement && b.isDisbursement) return 1;
      return (a.facilityId || '').localeCompare(b.facilityId || '') || a.installmentNo - b.installmentNo;
    });

  // Consolidate annual summaries across all facilities
  const selectedSet = new Set(selectedModelYears);
  const consolidatedByYear = new Map<number, AnnualRepaymentSummary>();
  if (facilities.length === 1) {
    for (const s of facilities[0].annualSummaries) {
      consolidatedByYear.set(s.financialYear, { ...s });
    }
  } else {
    // Track each facility's end-of-year closing balance across every year covered by ANY facility
    const allYearsSet = new Set<number>();
    for (const fac of facilities) {
      for (const s of fac.annualSummaries) allYearsSet.add(s.financialYear);
    }
    const sortedAllYears = Array.from(allYearsSet).sort((a, b) => a - b);

    // Precompute each facility's carried closing balance at each sorted year
    const facClosingAtYear = new Map<string, Map<number, number>>();
    for (const fac of facilities) {
      const fMap = new Map<number, number>();
      const facSummMap = new Map(fac.annualSummaries.map(s => [s.financialYear, s]));
      let runningFacClosing = fac.openingPrincipal;
      const firstFacYr = fac.effectiveFinancialYear ?? fac.annualSummaries[0]?.financialYear ?? sortedAllYears[0];
      for (const yr of sortedAllYears) {
        const s = facSummMap.get(yr);
        if (s) {
          runningFacClosing = s.closingBalance;
          fMap.set(yr, runningFacClosing);
        } else if (yr < firstFacYr) {
          fMap.set(yr, 0);
        } else {
          fMap.set(yr, runningFacClosing);
        }
      }
      facClosingAtYear.set(fac.facilityId, fMap);
    }

    for (const yr of sortedAllYears) {
      let installmentCount = 0;
      let totalPrincipal = 0;
      let totalProfit = 0;
      let totalGestationPayment = 0;
      let totalOverdueGestation = 0;
      let totalOverdueProfit = 0;
      let totalDebtService = 0;
      let disbursementAmount = 0;
      let closingBalance = 0;

      for (const fac of facilities) {
        const s = fac.annualSummaries.find(x => x.financialYear === yr);
        if (s) {
          installmentCount += s.installmentCount;
          totalPrincipal = r2(totalPrincipal + s.totalPrincipal);
          totalProfit = r2(totalProfit + s.totalProfit);
          totalGestationPayment = r2(totalGestationPayment + (s.totalGestationPayment || 0));
          totalOverdueGestation = r2(totalOverdueGestation + (s.totalOverdueGestation || 0));
          totalOverdueProfit = r2(totalOverdueProfit + (s.totalOverdueProfit || 0));
          totalDebtService = r2(totalDebtService + s.totalDebtService);
          disbursementAmount = r2(disbursementAmount + s.disbursementAmount);
        }
        closingBalance = r2(closingBalance + (facClosingAtYear.get(fac.facilityId)?.get(yr) ?? 0));
      }

      const yrBounds = getPeriodBoundsForFY(yr, financialYearEnd);
      consolidatedByYear.set(yr, {
        financialYear: yr,
        fyStartDateISO: yrBounds.fyStartDateISO,
        fyEndDateISO: yrBounds.fyEndDateISO,
        periodLabel: yrBounds.periodLabel,
        installmentCount,
        totalPrincipal,
        totalProfit,
        totalGestationPayment,
        totalOverdueGestation,
        totalOverdueProfit,
        totalDebtService,
        disbursementAmount,
        closingBalance,
        isSelectedInModel: selectedSet.has(yr),
      });
    }
  }

  const annualSummaries = Array.from(consolidatedByYear.values()).sort((a, b) => a.financialYear - b.financialYear);
  const includedRepRows = allNormalizedRows.filter(
    r => !r.isDisbursement && (includePreEffective || !r.isPreEffectiveDate)
  );
  const preEffectiveDateRowsCount = allNormalizedRows.filter(r => !r.isDisbursement && r.isPreEffectiveDate).length;

  const grandTotalPrincipal = r2(includedRepRows.reduce((s, r) => s + r.instPrincipal, 0));
  const grandTotalProfit = r2(includedRepRows.reduce((s, r) => s + r.instProfit, 0));
  const grandTotalGestationPayment = r2(includedRepRows.reduce((s, r) => s + r.gestationPayment, 0));
  const grandTotalOverdueGestation = r2(includedRepRows.reduce((s, r) => s + r.overdueGestation, 0));
  const grandTotalOverdueProfit = r2(includedRepRows.reduce((s, r) => s + r.overdueProfit, 0));
  const grandTotalDebtService = r2(
    grandTotalPrincipal +
      grandTotalProfit +
      grandTotalGestationPayment +
      grandTotalOverdueGestation +
      grandTotalOverdueProfit
  );

  const consolidatedOpeningPrincipal = r2(facilities.reduce((s, f) => s + f.openingPrincipal, 0));
  const finalClosingBalance =
    facilities.length === 1
      ? facilities[0].closingBalance
      : r2(facilities.reduce((s, f) => s + f.closingBalance, 0));

  const balanceDiscrepancyCount = facilityResults.reduce((s, fr) => s + fr.balanceDiscrepancyCount, 0);
  const rowTotalDiscrepancyCount = facilityResults.reduce((s, fr) => s + fr.rowTotalDiscrepancyCount, 0);

  const validationErrors: string[] = [];
  const validationWarnings: string[] = [];

  if (allNormalizedRows.filter(r => !r.isDisbursement).length === 0) {
    validationErrors.push('No valid repayment installment rows containing EMI Date, Inst. Principal, and Inst. Profit were found.');
  }

  const missingDateRows = allNormalizedRows.filter(r => !r.isDisbursement && (!r.emiDateISO || !/^\d{4}-\d{2}-\d{2}$/.test(r.emiDateISO)));
  if (missingDateRows.length > 0) {
    validationErrors.push(`${missingDateRows.length} installment row(s) have missing or unreadable EMI Dates.`);
  }

  if (preEffectiveDateRowsCount > 0 && !includePreEffective) {
    const effIso = facilities[0]?.effectiveDateISO || metadata.effectiveDateISO || metadata.disbursementDate || '';
    validationWarnings.push(
      `${preEffectiveDateRowsCount} installment row(s) dated before the effective/disbursement date (${effIso}) were excluded from post-rescheduling summaries to prevent retrospective application.`
    );
  }

  if (metadata.statedTotalPrincipal !== undefined && metadata.statedTotalPrincipal > 0) {
    const diff = Math.abs(grandTotalPrincipal - metadata.statedTotalPrincipal);
    if (diff > 1.0) {
      validationWarnings.push(
        `Extracted Principal sum (${grandTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) differs from stated Schedule Total (${metadata.statedTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) by ${diff.toFixed(2)}. Review rows or click Auto-Recalculate.`
      );
    }
  }

  if (metadata.statedTotalProfit !== undefined && metadata.statedTotalProfit > 0) {
    const diff = Math.abs(grandTotalProfit - metadata.statedTotalProfit);
    if (diff > 1.0) {
      validationWarnings.push(
        `Extracted Profit sum (${grandTotalProfit.toLocaleString(undefined, { maximumFractionDigits: 2 })}) differs from stated Schedule Total (${metadata.statedTotalProfit.toLocaleString(undefined, { maximumFractionDigits: 2 })}) by ${diff.toFixed(2)}. Review rows or click Auto-Recalculate.`
      );
    }
  }

  if (balanceDiscrepancyCount > 0) {
    validationWarnings.push(
      `${balanceDiscrepancyCount} row(s) show running Balance variance against (Previous Balance - Inst. Principal). Click "Auto-Calculate Balances & Totals" to normalize.`
    );
  }
  if (rowTotalDiscrepancyCount > 0) {
    validationWarnings.push(
      `${rowTotalDiscrepancyCount} row(s) show row Total variance against component sums. Click "Auto-Calculate Balances & Totals" to normalize.`
    );
  }

  const primaryMeta = facilities[0].metadata;
  const refPrincipal = metadata.rescheduledPrincipal ?? (facilities.length === 1 ? primaryMeta.rescheduledPrincipal : undefined) ?? metadata.investmentMade ?? consolidatedOpeningPrincipal;
  if (refPrincipal > 0 && includedRepRows.length > 0) {
    const loanDiff = Math.abs(grandTotalPrincipal - refPrincipal);
    if (loanDiff > 5) {
      validationWarnings.push(
        `Total extracted Inst. Principal (${grandTotalPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) differs from Rescheduled / Investment Principal (${refPrincipal.toLocaleString(undefined, { maximumFractionDigits: 2 })}) — verify remaining closing balance or partial horizon.`
      );
    }
  }

  const missingModelYears = annualSummaries.filter(s => !selectedSet.has(s.financialYear)).map(s => s.financialYear);
  if (missingModelYears.length > 0) {
    validationWarnings.push(
      `Schedule covers year(s) ${missingModelYears.join(', ')} not currently selected in the reporting horizon. Implementing will auto-include these years.`
    );
  }

  const consolidatedMissing = facilities.length === 1
    ? facilities[0].missingOrAmbiguousFields
    : facilities.flatMap(f =>
        f.missingOrAmbiguousFields.map(issue => ({
          ...issue,
          label: `[${f.facilityName}] ${issue.label}`,
        }))
      );

  const normalizedFyEnd = normalizeScheduleFyEnd(financialYearEnd);
  const inHorizonSummaries = selectedModelYears.length > 0
    ? annualSummaries.filter(s => selectedSet.has(s.financialYear))
    : annualSummaries;
  const outHorizonSummaries = selectedModelYears.length > 0
    ? annualSummaries.filter(s => !selectedSet.has(s.financialYear))
    : [];
  const selectedHorizonTotals = {
    principal: r2(inHorizonSummaries.reduce((s, a) => s + a.totalPrincipal, 0)),
    profit: r2(inHorizonSummaries.reduce((s, a) => s + a.totalProfit, 0)),
    debtService: r2(inHorizonSummaries.reduce((s, a) => s + a.totalDebtService, 0)),
    installmentCount: inHorizonSummaries.reduce((s, a) => s + a.installmentCount, 0),
    coveredYears: inHorizonSummaries.map(a => a.financialYear),
    outOfHorizonYears: outHorizonSummaries.map(a => a.financialYear),
    outOfHorizonRowCount: outHorizonSummaries.reduce((s, a) => s + a.installmentCount, 0),
    outOfHorizonPrincipal: r2(outHorizonSummaries.reduce((s, a) => s + a.totalPrincipal, 0)),
    outOfHorizonProfit: r2(outHorizonSummaries.reduce((s, a) => s + a.totalProfit, 0)),
  };

  const currentRowsSignature = buildScheduleRowsSignature(allNormalizedRows, normalizedFyEnd, includePreEffective);
  const preservedAiPeriodAnalysis =
    options?.existingAiPeriodAnalysis &&
    options.existingAiPeriodAnalysis.financialYearEnd === normalizedFyEnd &&
    options.existingAiPeriodAnalysis.rowsSignature === currentRowsSignature
      ? options.existingAiPeriodAnalysis
      : undefined;

  return {
    metadata: {
      ...metadata,
      interval: normalizeRepaymentInterval(metadata.interval || primaryMeta.interval) || primaryMeta.interval,
      originalLoanAmount: metadata.originalLoanAmount ?? primaryMeta.originalLoanAmount,
      openingOutstandingPrincipal: metadata.openingOutstandingPrincipal ?? primaryMeta.openingOutstandingPrincipal,
      rescheduledPrincipal:
        metadata.rescheduledPrincipal ??
        (facilities.length === 1 ? primaryMeta.rescheduledPrincipal : undefined) ??
        metadata.investmentMade ??
        consolidatedOpeningPrincipal,
      investmentMade:
        metadata.investmentMade ?? metadata.rescheduledPrincipal ?? consolidatedOpeningPrincipal,
      effectiveDate: metadata.effectiveDate ?? metadata.disbursementDate ?? primaryMeta.effectiveDate,
      effectiveDateISO: metadata.effectiveDateISO ?? primaryMeta.effectiveDateISO,
      disbursementDate: metadata.disbursementDate ?? metadata.effectiveDate ?? primaryMeta.disbursementDate,
      firstInstallmentDate: metadata.firstInstallmentDate ?? primaryMeta.firstInstallmentDate,
      expiryDate: metadata.expiryDate ?? primaryMeta.expiryDate,
      numberOfInstallments: metadata.numberOfInstallments ?? includedRepRows.length,
      gestationPeriod: metadata.gestationPeriod ?? '0 Days',
      lastInstallmentMinimized: metadata.lastInstallmentMinimized ?? 'No',
      annualProfitRatePct: metadata.annualProfitRatePct ?? primaryMeta.annualProfitRatePct,
      impliedAnnualProfitRatePct: metadata.impliedAnnualProfitRatePct ?? primaryMeta.impliedAnnualProfitRatePct,
      interestBasisDetected: metadata.interestBasisDetected ?? primaryMeta.interestBasisDetected,
      dateFormatDetected: effectiveFmt,
    },
    rows: allNormalizedRows,
    annualSummaries,
    grandTotalPrincipal,
    grandTotalProfit,
    grandTotalGestationPayment,
    grandTotalOverdueGestation,
    grandTotalOverdueProfit,
    grandTotalDebtService,
    closingBalance: finalClosingBalance,
    financialYearEnd: normalizedFyEnd,
    selectedHorizonTotals,
    validationErrors,
    validationWarnings,
    isValid: validationErrors.length === 0 && allNormalizedRows.filter(r => !r.isDisbursement).length > 0,
    facilities,
    preEffectiveDateRowsCount,
    includePreEffectiveRows: includePreEffective,
    missingOrAmbiguousFields: consolidatedMissing,
    ...(preservedAiPeriodAnalysis ? { aiPeriodAnalysis: preservedAiPeriodAnalysis } : {}),
  };
}

/**
 * Applies user corrections for missing or ambiguous metadata fields (never fabricating)
 * and re-evaluates effective dates, FY bucketing, and facility consolidations live.
 */
export function applyScheduleMetadataCorrections(
  schedule: ParsedRepaymentSchedule,
  corrections: LoanUserVerificationOverrides,
  financialYearEnd: string,
  selectedModelYears: number[]
): ParsedRepaymentSchedule {
  const nextMeta: RepaymentScheduleMetadata = {
    ...schedule.metadata,
    ...(corrections.disbursementDateRaw !== undefined
      ? {
          disbursementDate: corrections.disbursementDateRaw || undefined,
          effectiveDate: corrections.disbursementDateRaw || undefined,
          effectiveDateISO: corrections.disbursementDateRaw
            ? parseScheduleDate(corrections.disbursementDateRaw, schedule.metadata.dateFormatDetected === 'MM/DD/YYYY' ? 'MM/DD/YYYY' : 'DD/MM/YYYY') || undefined
            : undefined,
        }
      : {}),
    ...(corrections.originalLoanAmount !== undefined ? { originalLoanAmount: corrections.originalLoanAmount } : {}),
    ...(corrections.openingOutstandingPrincipal !== undefined
      ? { openingOutstandingPrincipal: corrections.openingOutstandingPrincipal }
      : {}),
    ...(corrections.rescheduledPrincipal !== undefined
      ? {
          rescheduledPrincipal: corrections.rescheduledPrincipal,
          investmentMade: corrections.rescheduledPrincipal,
        }
      : {}),
    ...(corrections.firstInstallmentDateRaw !== undefined
      ? { firstInstallmentDate: corrections.firstInstallmentDateRaw || undefined }
      : {}),
    ...(corrections.expiryDateRaw !== undefined ? { expiryDate: corrections.expiryDateRaw || undefined } : {}),
    ...(corrections.interval !== undefined ? { interval: normalizeRepaymentInterval(corrections.interval) } : {}),
    ...(corrections.applicableInterestRatePct !== undefined
      ? { annualProfitRatePct: corrections.applicableInterestRatePct }
      : {}),
  };

  const includePre =
    corrections.includePreEffectiveRows !== undefined
      ? corrections.includePreEffectiveRows
      : Boolean(schedule.includePreEffectiveRows);

  return rebuildScheduleSummaries(
    schedule.rows,
    nextMeta,
    financialYearEnd,
    selectedModelYears,
    undefined,
    { includePreEffectiveRows: includePre }
  );
}

/**
 * Automatically recalculates every row's Total Installment, sequential Running Balance,
 * annual aggregations, and stated totals after inline edits or structural adjustments.
 */
export function recalculateRepaymentSchedule(
  schedule: ParsedRepaymentSchedule,
  financialYearEnd: string,
  selectedModelYears: number[],
  dateFormatOverride?: 'DD/MM/YYYY' | 'MM/DD/YYYY'
): ParsedRepaymentSchedule {
  const rebuilt = rebuildScheduleSummaries(
    schedule.rows,
    schedule.metadata,
    financialYearEnd,
    selectedModelYears,
    dateFormatOverride,
    {
      recalculateRunningBalances: true,
      recalculateRowTotals: true,
      includePreEffectiveRows: Boolean(schedule.includePreEffectiveRows),
    }
  );
  return {
    ...rebuilt,
    metadata: {
      ...rebuilt.metadata,
      statedTotalPrincipal: rebuilt.grandTotalPrincipal,
      statedTotalProfit: rebuilt.grandTotalProfit,
    },
  };
}

/**
 * Generates an exact 9-column ABABIL-format amortization Repayment Schedule
 * with automated EMI/installment calculation, running balance, and zero final balance.
 */
export function generateStandardRepaymentSchedule(params: {
  investmentMade: number;
  annualProfitRatePct: number;
  numberOfInstallments: number;
  interval?: 'Monthly' | 'Quarterly' | 'Half-Yearly' | 'Yearly';
  disbursementDateRaw?: string;
  firstInstallmentDateRaw?: string;
  gestationPeriodDays?: number;
  financialYearEnd?: string;
  selectedModelYears?: number[];
}): ParsedRepaymentSchedule {
  const principal = r2(Math.max(1000, params.investmentMade));
  const interval = params.interval || 'Monthly';
  const periodsPerYear = interval === 'Quarterly' ? 4 : interval === 'Half-Yearly' ? 2 : interval === 'Yearly' ? 1 : 12;
  const nInst = Math.max(1, Math.round(params.numberOfInstallments));
  const ratePerPeriod = (Math.max(0, params.annualProfitRatePct) / 100) / periodsPerYear;
  const fyEnd = params.financialYearEnd || '31 December';
  const disbRaw = params.disbursementDateRaw || '01/01/2027';
  const disbISO = parseScheduleDate(disbRaw, 'DD/MM/YYYY') || '2027-01-01';
  const firstRaw = params.firstInstallmentDateRaw || disbRaw;
  const firstISO = parseScheduleDate(firstRaw, 'DD/MM/YYYY') || disbISO;

  const [fy0, fm0, fd0] = firstISO.split('-').map(Number);
  const addMonthsFormat = (baseY: number, baseM: number, baseD: number, monthsToAdd: number): { raw: string; iso: string } => {
    const dt = new Date(Date.UTC(baseY, baseM - 1 + monthsToAdd, baseD));
    const yy = dt.getUTCFullYear();
    const mm = dt.getUTCMonth() + 1;
    const dd = dt.getUTCDate();
    return {
      raw: `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yy}`,
      iso: `${yy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`,
    };
  };

  const stepMonths = 12 / periodsPerYear;
  const emi = ratePerPeriod > 0
    ? r2((principal * ratePerPeriod * Math.pow(1 + ratePerPeriod, nInst)) / (Math.pow(1 + ratePerPeriod, nInst) - 1))
    : r2(principal / nInst);

  const rows: RepaymentInstallmentRow[] = [
    {
      id: 'gen_0',
      installmentNo: 0,
      eventType: 'Disbursement',
      emiDateRaw: disbRaw,
      emiDateISO: disbISO,
      financialYear: getFinancialYearForDate(disbISO, fyEnd),
      instPrincipal: 0,
      instProfit: 0,
      gestationPayment: 0,
      overdueGestation: 0,
      overdueProfit: 0,
      balance: principal,
      totalInstallment: 0,
      isDisbursement: true,
    },
  ];

  let balance = principal;
  let lastDateRaw = firstRaw;
  for (let i = 1; i <= nInst; i++) {
    const dt = addMonthsFormat(fy0, fm0, fd0, i * stepMonths);
    lastDateRaw = dt.raw;
    const instProfit = r2(balance * ratePerPeriod);
    let instPrincipal = i === nInst ? r2(balance) : r2(Math.min(balance, Math.max(0, emi - instProfit)));
    if (i === nInst) instPrincipal = r2(balance);
    const nextBalance = r2(Math.max(0, balance - instPrincipal));
    const totalInstallment = r2(instPrincipal + instProfit);
    balance = nextBalance;
    rows.push({
      id: `gen_${i}`,
      installmentNo: i,
      eventType: `Repayment ${i}`,
      emiDateRaw: dt.raw,
      emiDateISO: dt.iso,
      financialYear: getFinancialYearForDate(dt.iso, fyEnd),
      instPrincipal,
      instProfit,
      gestationPayment: 0,
      overdueGestation: 0,
      overdueProfit: 0,
      balance: nextBalance,
      totalInstallment,
      isDisbursement: false,
    });
  }

  const totP = r2(rows.filter(r => !r.isDisbursement).reduce((s, r) => s + r.instPrincipal, 0));
  const totPr = r2(rows.filter(r => !r.isDisbursement).reduce((s, r) => s + r.instProfit, 0));

  return rebuildScheduleSummaries(
    rows,
    {
      sourceFileName: 'Generated_Rescheduled_Repayment_Schedule.pdf',
      parserMethod: 'generated',
      investmentMade: principal,
      interval,
      numberOfInstallments: nInst,
      gestationPeriod: `${params.gestationPeriodDays ?? 0} Days`,
      disbursementDate: disbRaw,
      firstInstallmentDate: firstRaw,
      expiryDate: lastDateRaw,
      lastInstallmentMinimized: 'No',
      annualProfitRatePct: params.annualProfitRatePct,
      statedTotalPrincipal: totP,
      statedTotalProfit: totPr,
      dateFormatDetected: 'DD/MM/YYYY',
      uploadedAt: new Date().toISOString(),
    },
    fyEnd,
    params.selectedModelYears || [],
    'DD/MM/YYYY',
    { recalculateRunningBalances: true, recalculateRowTotals: true }
  );
}

// ---------------- TABLE GRID PARSER (SHARED FOR PDF, EXCEL, CSV, PASTE) ---------------- //

interface GridCell {
  x: number;
  text: string;
}

function normalizeHeader(h: string): string {
  return h.toLowerCase().replace(/[^a-z0-9]/g, '');
}

type ColumnRole =
  | 'eventType'
  | 'emiDate'
  | 'instPrincipal'
  | 'instProfit'
  | 'gestationPayment'
  | 'overdueGestation'
  | 'overdueProfit'
  | 'balance'
  | 'total';

function matchColumnRole(headerText: string): ColumnRole | null {
  const norm = normalizeHeader(headerText);
  if (!norm) return null;
  if (
    norm.includes('event') ||
    norm === 'sl' ||
    norm === 'slno' ||
    norm === 'serial' ||
    norm === 'instno' ||
    norm === 'instalmentno' ||
    norm === 'installmentno' ||
    norm === 'installmentnumber' ||
    norm === 'instalmentnumber' ||
    norm === 'paymentno' ||
    norm === 'period' ||
    norm === 'particulars' ||
    norm === 'description' ||
    norm === 'no'
  ) {
    return 'eventType';
  }
  if (
    norm.includes('emidate') ||
    norm.includes('duedate') ||
    norm.includes('paymentdate') ||
    norm.includes('scheduledate') ||
    norm.includes('repaymentdate') ||
    norm.includes('repaymentscheduledate') ||
    norm.includes('installmentdate') ||
    norm.includes('instalmentdate') ||
    norm.includes('installmentduedate') ||
    norm.includes('instalmentduedate') ||
    norm.includes('valuedate') ||
    norm === 'date'
  ) {
    return 'emiDate';
  }
  if (
    norm.includes('instprincipal') ||
    norm.includes('instalmentprincipal') ||
    norm.includes('installmentprincipal') ||
    norm === 'principal' ||
    norm === 'principaltk' ||
    norm === 'principalbdt' ||
    norm.includes('principalpaid') ||
    norm.includes('principalamount') ||
    norm.includes('principalrepayment') ||
    norm.includes('principalpayment') ||
    norm.includes('principalcomponent') ||
    norm.includes('principalportion') ||
    norm.includes('scheduledprincipal') ||
    norm.includes('capitalrepayment')
  ) {
    return 'instPrincipal';
  }
  if (
    norm.includes('instprofit') ||
    norm.includes('instalmentprofit') ||
    norm.includes('installmentprofit') ||
    norm === 'profit' ||
    norm === 'interest' ||
    norm.includes('profitamount') ||
    norm.includes('profitpaid') ||
    norm.includes('profitrepayment') ||
    norm.includes('profitcomponent') ||
    norm.includes('interestamount') ||
    norm.includes('interestpaid') ||
    norm.includes('interestpayment') ||
    norm.includes('interestcomponent') ||
    norm.includes('interestportion') ||
    norm.includes('scheduledinterest') ||
    norm === 'markup' ||
    norm === 'markupamount' ||
    norm === 'financecost'
  ) {
    return 'instProfit';
  }
  if (norm.includes('gestationpayment') || norm === 'gestation') return 'gestationPayment';
  if (norm.includes('overduegest')) return 'overdueGestation';
  if (norm.includes('overdueprofit') || norm.includes('overdueinterest')) return 'overdueProfit';
  if (
    norm === 'balance' ||
    norm === 'balancetk' ||
    norm === 'balancebdt' ||
    norm.includes('closingbalance') ||
    norm.includes('endingbalance') ||
    norm.includes('remainingbalance') ||
    norm.includes('closingprincipal') ||
    norm.includes('loanbalance') ||
    norm.includes('outstanding') ||
    norm.includes('principalbalance')
  ) {
    return 'balance';
  }
  if (
    norm === 'total' ||
    norm === 'emi' ||
    norm === 'emiamount' ||
    norm === 'installment' ||
    norm === 'instalment' ||
    norm.includes('totalinstallment') ||
    norm.includes('totalinstalment') ||
    norm.includes('installmentamount') ||
    norm.includes('instalmentamount') ||
    norm.includes('monthlyinstallment') ||
    norm.includes('monthlyinstalment') ||
    norm.includes('totalpayment') ||
    norm.includes('paymentamount') ||
    norm.includes('totalrepayment') ||
    norm === 'totalemi' ||
    norm === 'totaldue'
  ) {
    return 'total';
  }
  return null;
}

const METADATA_DATE_PATTERN = /(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{4}-\d{2}-\d{2}|[0-9]{1,2}[-\s/][A-Za-z]{3,9}[-\s/,]+\d{2,4})/;

function extractFacilityHeaderMetadata(lineJoined: string) {
  const out: Partial<RepaymentScheduleMetadata> = {};
  const origM = lineJoined.match(
    /(?:original\s*loan\s*amount|sanctioned\s*(?:limit|amount)|existing\s*loan\s*amount)\s*(?:\([^)]*\))?\s*[:\-–=]*\s*(?:BDT|Tk\.?|USD|EUR|GBP|INR|AED|[৳$€£])?\s*(\d[\d,]*(?:\.\d+)?)(?![A-Za-z])/i
  );
  if (origM) out.originalLoanAmount = parseScheduleNumber(origM[1]);
  const openOutM = lineJoined.match(
    /(?:opening\s*outstanding\s*principal|opening\s*principal|opening\s*balance)\s*(?:\([^)]*\))?\s*[:\-–=]*\s*(?:BDT|Tk\.?|USD|EUR|GBP|INR|AED|[৳$€£])?\s*(\d[\d,]*(?:\.\d+)?)(?![A-Za-z])/i
  );
  if (openOutM) out.openingOutstandingPrincipal = parseScheduleNumber(openOutM[1]);
  const invM = lineJoined.match(
    /(?:investment\s*made|loan\s*(?:amount|principal)|facility\s*amount|disbursed\s*amount|amount\s*financed|principal\s*amount)\s*(?:\([^)]*\))?\s*[:\-–=]*\s*(?:BDT|Tk\.?|USD|EUR|GBP|INR|AED|[৳$€£])?\s*(\d[\d,]*(?:\.\d+)?)(?![A-Za-z])/i
  );
  if (invM && !/original\s*loan\s*amount/i.test(lineJoined)) {
    out.investmentMade = parseScheduleNumber(invM[1]);
  }
  const reschM = lineJoined.match(
    /rescheduled\s*(?:principal|loan|amount)\s*(?:\([^)]*\))?\s*[:\-–=]*\s*(?:BDT|Tk\.?|USD|EUR|GBP|INR|AED|[৳$€£])?\s*(\d[\d,]*(?:\.\d+)?)(?![A-Za-z])/i
  );
  if (reschM) {
    const val = parseScheduleNumber(reschM[1]);
    out.rescheduledPrincipal = val;
    if (out.investmentMade === undefined) out.investmentMade = val;
  }
  const intM = lineJoined.match(/(?:install?ment\s*frequency|repayment\s*frequency|frequency|interval)\s*[:\-–=]?\s*([A-Za-z-]+)/i);
  if (intM) out.interval = normalizeRepaymentInterval(intM[1]);
  const numM = lineJoined.match(/(?:number\s*of\s*install?ment(?:s)?|no\.?\s*of\s*install?ment(?:s)?|total\s*install?ment(?:s)?|tenor\s*(?:\(months\))?)\s*[:\-–=]?\s*(\d+)/i);
  if (numM) out.numberOfInstallments = Number(numM[1]);
  const gestM = lineJoined.match(/gestation\s*period\s*[:\-–=]?\s*([0-9]+\s*(?:days?|months?|years?)?)/i);
  if (gestM) out.gestationPeriod = gestM[1].trim();
  const disbM = lineJoined.match(
    new RegExp(
      `(?:rescheduling\\s*(?:effective\\s*)?date|effective\\s*date|disbursement\\s*date|sanction\\s*date|loan\\s*date|value\\s*date)\\s*[:\\-–=]?\\s*${METADATA_DATE_PATTERN.source}`,
      'i'
    )
  );
  if (disbM) {
    if (/effective|reschedul/i.test(disbM[0])) out.effectiveDate = disbM[1].trim();
    out.disbursementDate = disbM[1].trim();
  }
  const firstM = lineJoined.match(
    new RegExp(
      `(?:1st\\s*install?ment\\s*date|first\\s*(?:install?ment|repayment|payment)\\s*date|repayment\\s*commencement\\s*date|commencement\\s*date|start\\s*date)\\s*[:\\-–=]?\\s*${METADATA_DATE_PATTERN.source}`,
      'i'
    )
  );
  if (firstM) out.firstInstallmentDate = firstM[1].trim();
  const expM = lineJoined.match(
    new RegExp(
      `(?:expiry\\s*date|final\\s*(?:repayment|maturity)\\s*date|maturity\\s*date|end\\s*date)\\s*[:\\-–=]?\\s*${METADATA_DATE_PATTERN.source}`,
      'i'
    )
  );
  if (expM) out.expiryDate = expM[1].trim();
  const minM = lineJoined.match(/last\s*install?ment\s*size\s*minimized\s*:?\s*(yes|no)/i);
  if (minM) out.lastInstallmentMinimized = minM[1];
  const rateM = lineJoined.match(/(?:interest\s*rate|profit\s*rate|rate\s*of\s*(?:interest|profit)|markup\s*rate|annual\s*(?:interest|profit)\s*rate|applicable\s*(?:interest|profit)\s*rate)\s*(?:\(%\s*(?:p\.?a\.?)?\)|%)?\s*[:\-–=]?\s*(\d{1,2}(?:\.\d{1,4})?)\s*%?/i);
  if (rateM) {
    const rateVal = Number(rateM[1]);
    if (Number.isFinite(rateVal) && rateVal > 0 && rateVal <= 45) {
      out.annualProfitRatePct = rateVal;
    }
  }
  const facM = lineJoined.match(/(?:facility\s*(?:name|id)?|loan\s*account|term\s*loan)\s*(?:#|no\.?|:)?\s*([A-Za-z0-9\-\/\s]{2,40})/i);
  if (facM && !/repayment|schedule|date|principal|profit|amount/i.test(facM[1])) {
    out.facilityName = facM[1].trim();
  }
  return out;
}

function isMetadataOrFooterLine(lineJoined: string): boolean {
  const s = lineJoined.trim();
  if (!s) return true;
  if (/^\s*page\s+\d+\s*(?:of\s*\d+)?\s*$/i.test(s)) return true;
  if (/^\s*prepared\s*by\s*:/i.test(s)) return true;
  if (
    /^\s*(?:original\s*loan\s*amount|sanctioned\s*(?:limit|amount)|opening\s*outstanding\s*principal|rescheduled\s*(?:principal|loan|amount)|investment\s*made|install?ment\s*frequency|repayment\s*frequency|number\s*of\s*install?ments?|gestation\s*period|disbursement\s*date|effective\s*date|rescheduling\s*(?:effective\s*)?date|1st\s*install?ment\s*date|first\s*(?:install?ment|repayment|payment)\s*date|commencement\s*date|expiry\s*date|maturity\s*date|last\s*install?ment\s*size\s*minimized|applicable\s*(?:interest|profit)\s*rate|interest\s*rate|profit\s*rate|print\s*date|generated\s*on)\s*[:\-–=]/i.test(
      s
    )
  ) {
    return true;
  }
  return false;
}

function parseRowsFromStringMatrix(
  matrix: string[][],
  metadataBase: Omit<RepaymentScheduleMetadata, 'dateFormatDetected' | 'uploadedAt'>,
  financialYearEnd: string,
  selectedModelYears: number[]
): ParsedRepaymentSchedule {
  let headerIdx = -1;
  let colMap: Partial<Record<ColumnRole, number>> = {};

  const rawRowsToParse: {
    eventType: string;
    dateRaw: string;
    instPrincipal: number;
    instProfit: number;
    gestationPayment: number;
    overdueGestation: number;
    overdueProfit: number;
    balance: number;
    total: number;
    isDisbursement: boolean;
    facilityId: string;
    facilityName: string;
  }[] = [];

  let metaOriginalLoan = metadataBase.originalLoanAmount;
  let metaOpeningOutstanding = metadataBase.openingOutstandingPrincipal;
  let metaRescheduledPrincipal = metadataBase.rescheduledPrincipal;
  let metaInvestment = metadataBase.investmentMade;
  let metaInterval = metadataBase.interval;
  let metaNumInst = metadataBase.numberOfInstallments;
  let metaGestationPeriod = metadataBase.gestationPeriod;
  let metaDisbDate = metadataBase.disbursementDate;
  let metaEffectiveDate = metadataBase.effectiveDate;
  let metaFirstDate = metadataBase.firstInstallmentDate;
  let metaExpiryDate = metadataBase.expiryDate;
  let metaLastMin = metadataBase.lastInstallmentMinimized;
  let metaAnnualRate = metadataBase.annualProfitRatePct;
  let metaPreparedByNote = metadataBase.preparedByNote;
  let statedTotalPrincipal = metadataBase.statedTotalPrincipal;
  let statedTotalProfit = metadataBase.statedTotalProfit;

  let facilityCounter = 1;
  let currentFacilityId = metadataBase.facilityId || 'facility_1';
  let currentFacilityName = metadataBase.facilityName || 'Facility 1';
  let currentFacilityHasRows = false;

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r];
    const joined = row.join(' ').trim();
    if (!joined) continue;

    if (/Prepared\s*By\s*:/i.test(joined)) {
      metaPreparedByNote = joined.replace(/\s+/g, ' ').trim();
      continue;
    }

    // Detect explicit Facility section delimiter (e.g., "Facility 2: Machinery Loan" or "Term Loan - II")
    const explicitFacilityBanner = joined.match(/^\s*(?:facility\s*(?:#|\d+|no\.?)?\s*[:\-–]\s*.+|term\s*loan\s*(?:ii|iii|iv|\d+|[:\-–]).+|loan\s*account\s*(?:#|no\.?)?\s*[:\-–]\s*.+)\s*$/i);
    if (explicitFacilityBanner && currentFacilityHasRows) {
      facilityCounter += 1;
      currentFacilityId = `facility_${facilityCounter}`;
      currentFacilityName = joined.replace(/\s+/g, ' ').trim();
      currentFacilityHasRows = false;
      headerIdx = -1;
      continue;
    }

    // Check if row is a table header row (support already-normalized role headers or raw text headers)
    const candidateMap: Partial<Record<ColumnRole, number>> = {};
    const knownRoles = new Set<ColumnRole>([
      'eventType',
      'emiDate',
      'instPrincipal',
      'instProfit',
      'gestationPayment',
      'overdueGestation',
      'overdueProfit',
      'balance',
      'total',
    ]);
    row.forEach((cell, cIdx) => {
      const trimmedCell = cell.trim() as ColumnRole;
      const role = knownRoles.has(trimmedCell) ? trimmedCell : matchColumnRole(cell);
      if (role && candidateMap[role] === undefined) {
        candidateMap[role] = cIdx;
      }
    });
    if (
      candidateMap.emiDate !== undefined &&
      (candidateMap.instPrincipal !== undefined || candidateMap.instProfit !== undefined)
    ) {
      if (headerIdx === -1) {
        headerIdx = r;
        colMap = candidateMap;
      } else {
        colMap = candidateMap;
      }
      continue;
    }

    // Extract metadata lines (accumulate monetary principals across distinct facility sections)
    const parsedMeta = extractFacilityHeaderMetadata(joined);
    if (parsedMeta.originalLoanAmount !== undefined) {
      metaOriginalLoan = facilityCounter > 1 && !currentFacilityHasRows
        ? (metaOriginalLoan ?? 0) + parsedMeta.originalLoanAmount
        : (metaOriginalLoan ?? parsedMeta.originalLoanAmount);
    }
    if (parsedMeta.openingOutstandingPrincipal !== undefined) {
      metaOpeningOutstanding = facilityCounter > 1 && !currentFacilityHasRows
        ? (metaOpeningOutstanding ?? 0) + parsedMeta.openingOutstandingPrincipal
        : (metaOpeningOutstanding ?? parsedMeta.openingOutstandingPrincipal);
    }
    if (parsedMeta.rescheduledPrincipal !== undefined) {
      metaRescheduledPrincipal = facilityCounter > 1 && !currentFacilityHasRows
        ? (metaRescheduledPrincipal ?? 0) + parsedMeta.rescheduledPrincipal
        : (metaRescheduledPrincipal ?? parsedMeta.rescheduledPrincipal);
    }
    if (parsedMeta.investmentMade !== undefined) {
      metaInvestment = facilityCounter > 1 && !currentFacilityHasRows
        ? (metaInvestment ?? 0) + parsedMeta.investmentMade
        : (metaInvestment ?? parsedMeta.investmentMade);
    }
    if (parsedMeta.interval && !metaInterval) metaInterval = parsedMeta.interval;
    if (parsedMeta.numberOfInstallments !== undefined && metaNumInst === undefined) {
      metaNumInst = parsedMeta.numberOfInstallments;
    }
    if (parsedMeta.gestationPeriod && !metaGestationPeriod) metaGestationPeriod = parsedMeta.gestationPeriod;
    if (parsedMeta.disbursementDate && !metaDisbDate) metaDisbDate = parsedMeta.disbursementDate;
    if (parsedMeta.effectiveDate && !metaEffectiveDate) metaEffectiveDate = parsedMeta.effectiveDate;
    if (parsedMeta.firstInstallmentDate && !metaFirstDate) metaFirstDate = parsedMeta.firstInstallmentDate;
    if (parsedMeta.expiryDate && !metaExpiryDate) metaExpiryDate = parsedMeta.expiryDate;
    if (parsedMeta.lastInstallmentMinimized && !metaLastMin) metaLastMin = parsedMeta.lastInstallmentMinimized;
    if (parsedMeta.annualProfitRatePct !== undefined && metaAnnualRate === undefined) {
      metaAnnualRate = parsedMeta.annualProfitRatePct;
    }
    if (parsedMeta.facilityName && !currentFacilityHasRows && currentFacilityName === 'Facility 1') {
      currentFacilityName = parsedMeta.facilityName;
    }

    if (isMetadataOrFooterLine(joined)) continue;
    if (headerIdx !== -1 && r < headerIdx) continue;

    // Check Total footer row
    if (/^\s*total\s*:?\s*$/i.test(row[0] || '') || /\btotal\s*:/i.test(joined)) {
      if (colMap.instPrincipal !== undefined && row[colMap.instPrincipal]) {
        const val = parseScheduleNumber(row[colMap.instPrincipal]);
        if (val > 0) statedTotalPrincipal = (statedTotalPrincipal || 0) + (facilityCounter > 1 ? 0 : val);
      }
      if (colMap.instProfit !== undefined && row[colMap.instProfit]) {
        const val = parseScheduleNumber(row[colMap.instProfit]);
        if (val > 0) statedTotalProfit = (statedTotalProfit || 0) + (facilityCounter > 1 ? 0 : val);
      }
      continue;
    }

    if (headerIdx !== -1 && r > headerIdx) {
      const eventType =
        colMap.eventType !== undefined ? (row[colMap.eventType] || '').trim() : `Repayment ${rawRowsToParse.length + 1}`;
      let dateRaw = colMap.emiDate !== undefined ? (row[colMap.emiDate] || '').trim() : '';
      // Convert unformatted 5-digit Excel serial strings found strictly in the identified EMI Date column
      if (/^\d{5}(?:\.\d+)?$/.test(dateRaw)) {
        const serialNum = Number(dateRaw);
        const serialIso = parseScheduleDate(serialNum, 'EXCEL_SERIAL');
        if (serialIso) dateRaw = serialIso;
      }
      const isDisb = /disburs|effective/i.test(eventType);
      const instPrincipal = colMap.instPrincipal !== undefined ? parseScheduleNumber(row[colMap.instPrincipal]) : 0;
      const instProfit = colMap.instProfit !== undefined ? parseScheduleNumber(row[colMap.instProfit]) : 0;
      const gestationPayment =
        colMap.gestationPayment !== undefined ? parseScheduleNumber(row[colMap.gestationPayment]) : 0;
      const overdueGestation =
        colMap.overdueGestation !== undefined ? parseScheduleNumber(row[colMap.overdueGestation]) : 0;
      const overdueProfit = colMap.overdueProfit !== undefined ? parseScheduleNumber(row[colMap.overdueProfit]) : 0;
      const balance = colMap.balance !== undefined ? parseScheduleNumber(row[colMap.balance]) : 0;
      const total =
        colMap.total !== undefined
          ? parseScheduleNumber(row[colMap.total])
          : r2(instPrincipal + instProfit + gestationPayment);

      if (!dateRaw && instPrincipal === 0 && instProfit === 0) continue;
      if (!isDisb && instPrincipal === 0 && instProfit === 0 && balance === 0) continue;

      currentFacilityHasRows = true;
      rawRowsToParse.push({
        eventType: eventType || `Repayment ${rawRowsToParse.length + 1}`,
        dateRaw,
        instPrincipal,
        instProfit,
        gestationPayment,
        overdueGestation,
        overdueProfit,
        balance,
        total,
        isDisbursement: isDisb,
        facilityId: currentFacilityId,
        facilityName: currentFacilityName,
      });
    } else if (headerIdx === -1) {
      const dateCellIdx = row.findIndex(
        c =>
          /^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(c.trim()) ||
          /^\d{1,2}[-\s/][A-Za-z]{3,9}[-\s/]\d{2,4}$/.test(c.trim())
      );
      if (dateCellIdx !== -1) {
        const numsAfter = row.slice(dateCellIdx + 1).map(c => parseScheduleNumber(c));
        const hasPositiveAmount = numsAfter.some(n => n > 0);
        const labelBefore = row.slice(0, dateCellIdx).join(' ').trim();
        const isHeaderMetadataDateRow =
          !hasPositiveAmount ||
          /(?:disbursement|effective|rescheduling|sanction|loan|agreement|approval|value|start|end|print|issue|1st\s*install?ment|first\s*(?:install?ment|repayment|payment)|commencement|expiry|maturity)\s*date/i.test(
            labelBefore
          );
        if (isHeaderMetadataDateRow) continue;
        const eventType = dateCellIdx > 0 ? row[0].trim() : `Repayment ${rawRowsToParse.length + 1}`;
        const isDisb = /disburs|effective/i.test(eventType);
        const instPrincipal = isDisb ? 0 : numsAfter[0] ?? 0;
        const instProfit = isDisb ? 0 : numsAfter[1] ?? 0;
        const balance = numsAfter.length >= 6 ? numsAfter[numsAfter.length - 2] : numsAfter[2] ?? 0;
        const total = numsAfter.length >= 3 ? numsAfter[numsAfter.length - 1] : r2(instPrincipal + instProfit);
        currentFacilityHasRows = true;
        rawRowsToParse.push({
          eventType,
          dateRaw: row[dateCellIdx].trim(),
          instPrincipal,
          instProfit,
          gestationPayment: 0,
          overdueGestation: 0,
          overdueProfit: 0,
          balance,
          total,
          isDisbursement: isDisb,
          facilityId: currentFacilityId,
          facilityName: currentFacilityName,
        });
      }
    }
  }

  const detectedDateFmt = detectSlashDateFormat(
    rawRowsToParse.map(r => r.dateRaw).filter(Boolean),
    metaInterval
  );

  let repCount = 0;
  const rows: RepaymentInstallmentRow[] = rawRowsToParse
    .map((r, i) => {
      const iso = parseScheduleDate(r.dateRaw, detectedDateFmt);
      if (!iso) return null;
      if (!r.isDisbursement) repCount += 1;
      return {
        id: `inst_${i + 1}`,
        installmentNo: r.isDisbursement ? 0 : repCount,
        eventType: r.eventType,
        emiDateRaw: r.dateRaw,
        emiDateISO: iso,
        financialYear: getFinancialYearForDate(iso, financialYearEnd),
        instPrincipal: r.instPrincipal,
        instProfit: r.instProfit,
        gestationPayment: r.gestationPayment,
        overdueGestation: r.overdueGestation,
        overdueProfit: r.overdueProfit,
        balance: r.balance,
        totalInstallment: r.total,
        isDisbursement: r.isDisbursement,
        facilityId: r.facilityId,
        facilityName: r.facilityName,
      };
    })
    .filter((x): x is NonNullable<typeof x> => x !== null);

  return rebuildScheduleSummaries(
    rows,
    {
      ...metadataBase,
      originalLoanAmount: metaOriginalLoan,
      openingOutstandingPrincipal: metaOpeningOutstanding,
      rescheduledPrincipal: metaRescheduledPrincipal,
      investmentMade: metaInvestment,
      interval: metaInterval,
      numberOfInstallments: metaNumInst,
      gestationPeriod: metaGestationPeriod,
      disbursementDate: metaDisbDate,
      effectiveDate: metaEffectiveDate ?? metaDisbDate,
      firstInstallmentDate: metaFirstDate,
      expiryDate: metaExpiryDate,
      lastInstallmentMinimized: metaLastMin,
      preparedByNote: metaPreparedByNote,
      annualProfitRatePct: metaAnnualRate,
      statedTotalPrincipal: facilityCounter > 1 ? undefined : statedTotalPrincipal,
      statedTotalProfit: facilityCounter > 1 ? undefined : statedTotalProfit,
      dateFormatDetected: detectedDateFmt,
      uploadedAt: new Date().toISOString(),
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- PDF EXTRACTION (pdfjs-dist geometric column mapper) ---------------- //

export async function parseRepaymentSchedulePDF(
  file: File,
  financialYearEnd: string,
  selectedModelYears: number[]
): Promise<ParsedRepaymentSchedule> {
  const buf = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({
    data: new Uint8Array(buf),
    verbosity: 0,
  }).promise;

  interface PdfTextNode {
    x: number;
    y: number;
    width: number;
    str: string;
  }

  const allMatrixRows: string[][] = [];
  let headerColumnRanges: { role: ColumnRole; xMin: number; xMax: number; xCenter: number }[] = [];
  let metaOriginalLoan: number | undefined;
  let metaOpeningOutstanding: number | undefined;
  let metaRescheduledPrincipal: number | undefined;
  let metaInvestment: number | undefined;
  let metaInterval: string | undefined;
  let metaNumInst: number | undefined;
  let metaGestationPeriod: string | undefined;
  let metaDisbDate: string | undefined;
  let metaEffectiveDate: string | undefined;
  let metaFirstDate: string | undefined;
  let metaExpiryDate: string | undefined;
  let metaLastMin: string | undefined;
  let metaPreparedByNote: string | undefined;
  let metaAnnualRate: number | undefined;
  let statedTotalPrincipal: number | undefined;
  let statedTotalProfit: number | undefined;

  const extractNodesIntoMatrix = (pageNodes: PdfTextNode[]) => {
    // Cluster nodes into horizontal rows by Y coordinate (within +-4.0pt)
    const rowBuckets: { y: number; nodes: (GridCell & { width: number })[] }[] = [];
    for (const node of pageNodes) {
      if (!node.str.trim()) continue;
      let bucket = rowBuckets.find(b => Math.abs(b.y - node.y) <= 4.0);
      if (!bucket) {
        bucket = { y: node.y, nodes: [] };
        rowBuckets.push(bucket);
      }
      bucket.nodes.push({ x: node.x, width: node.width, text: node.str.trim() });
    }

    // Sort top-to-bottom (higher PDF Y = top of page)
    rowBuckets.sort((a, b) => b.y - a.y);

    for (const bucket of rowBuckets) {
      bucket.nodes.sort((a, b) => a.x - b.x);
      const mergedCells: (GridCell & { width: number })[] = [];
      for (const cell of bucket.nodes) {
        const last = mergedCells[mergedCells.length - 1];
        const lastEnd = last ? last.x + (last.width > 0 ? last.width : last.text.length * 4.0) : 0;
        if (last && cell.x - lastEnd < 5.5) {
          const newEnd = Math.max(lastEnd, cell.x + (cell.width > 0 ? cell.width : cell.text.length * 4.0));
          last.text = `${last.text} ${cell.text}`.trim();
          last.width = newEnd - last.x;
        } else {
          mergedCells.push({ ...cell });
        }
      }

      const lineJoined = mergedCells.map(c => c.text).join(' ');
      const parsedMeta = extractFacilityHeaderMetadata(lineJoined);
      if (parsedMeta.originalLoanAmount !== undefined && metaOriginalLoan === undefined) metaOriginalLoan = parsedMeta.originalLoanAmount;
      if (parsedMeta.openingOutstandingPrincipal !== undefined && metaOpeningOutstanding === undefined) metaOpeningOutstanding = parsedMeta.openingOutstandingPrincipal;
      if (parsedMeta.rescheduledPrincipal !== undefined && metaRescheduledPrincipal === undefined) metaRescheduledPrincipal = parsedMeta.rescheduledPrincipal;
      if (parsedMeta.investmentMade !== undefined && metaInvestment === undefined) metaInvestment = parsedMeta.investmentMade;
      if (parsedMeta.interval && !metaInterval) metaInterval = parsedMeta.interval;
      if (parsedMeta.numberOfInstallments !== undefined && metaNumInst === undefined) metaNumInst = parsedMeta.numberOfInstallments;
      if (parsedMeta.gestationPeriod && !metaGestationPeriod) metaGestationPeriod = parsedMeta.gestationPeriod;
      if (parsedMeta.disbursementDate && !metaDisbDate) metaDisbDate = parsedMeta.disbursementDate;
      if (parsedMeta.effectiveDate && !metaEffectiveDate) metaEffectiveDate = parsedMeta.effectiveDate;
      if (parsedMeta.firstInstallmentDate && !metaFirstDate) metaFirstDate = parsedMeta.firstInstallmentDate;
      if (parsedMeta.expiryDate && !metaExpiryDate) metaExpiryDate = parsedMeta.expiryDate;
      if (parsedMeta.lastInstallmentMinimized && !metaLastMin) metaLastMin = parsedMeta.lastInstallmentMinimized;
      if (parsedMeta.annualProfitRatePct !== undefined && metaAnnualRate === undefined) metaAnnualRate = parsedMeta.annualProfitRatePct;
      if (/Prepared\s*By\s*:/i.test(lineJoined)) {
        metaPreparedByNote = lineJoined.trim();
        continue;
      }

      // Preserve explicit Facility banners in matrix for multi-facility PDF parsing
      if (/^\s*(?:facility\s*(?:#|\d+|no\.?)?\s*[:\-–]\s*.+|term\s*loan\s*(?:ii|iii|iv|\d+|[:\-–]).+|loan\s*account\s*(?:#|no\.?)?\s*[:\-–]\s*.+)\s*$/i.test(lineJoined)) {
        allMatrixRows.push([lineJoined.trim()]);
        continue;
      }

      // Check if this row is a table header row
      const matchedCols: { role: ColumnRole; x: number; text: string }[] = [];
      for (const c of mergedCells) {
        const role = matchColumnRole(c.text);
        if (role && !matchedCols.some(m => m.role === role)) {
          matchedCols.push({ role, x: c.x, text: c.text });
        }
      }
      if (
        matchedCols.some(m => m.role === 'emiDate') &&
        (matchedCols.some(m => m.role === 'instPrincipal') || matchedCols.some(m => m.role === 'instProfit'))
      ) {
        matchedCols.sort((a, b) => a.x - b.x);
        headerColumnRanges = matchedCols.map((col, idx) => {
          const prevX = idx > 0 ? (matchedCols[idx - 1].x + col.x) / 2 : -1e6;
          const nextX = idx < matchedCols.length - 1 ? (col.x + matchedCols[idx + 1].x) / 2 : 1e6;
          return {
            role: col.role,
            xMin: prevX,
            xMax: nextX,
            xCenter: col.x,
          };
        });

        // Always emit column role header row (even after facility banners or on continuation pages)
        allMatrixRows.push(headerColumnRanges.map(h => h.role));
        continue;
      }

      // Skip repeated Page 2+ metadata/header/footer lines so they never parse as phantom installment rows
      if (isMetadataOrFooterLine(lineJoined)) {
        continue;
      }

      if (headerColumnRanges.length > 0) {
        const rowArr = new Array<string>(headerColumnRanges.length).fill('');
        for (const rawNode of bucket.nodes) {
          let bestColIdx = 0;
          let bestDist = Infinity;
          headerColumnRanges.forEach((col, idx) => {
            const dist = Math.abs(rawNode.x - col.xCenter);
            if (dist < bestDist) {
              bestDist = dist;
              bestColIdx = idx;
            }
          });
          rowArr[bestColIdx] = rowArr[bestColIdx]
            ? `${rowArr[bestColIdx]} ${rawNode.text}`.trim()
            : rawNode.text;
        }

        if (/^\s*total\s*:?/i.test(rowArr[0] || '') || /\btotal\s*:/i.test(lineJoined)) {
          const pIdx = headerColumnRanges.findIndex(h => h.role === 'instPrincipal');
          const prIdx = headerColumnRanges.findIndex(h => h.role === 'instProfit');
          if (pIdx >= 0 && rowArr[pIdx]) statedTotalPrincipal = parseScheduleNumber(rowArr[pIdx]);
          if (prIdx >= 0 && rowArr[prIdx]) statedTotalProfit = parseScheduleNumber(rowArr[prIdx]);
        } else {
          allMatrixRows.push(rowArr);
        }
      }
    }
  };

  const pageTextResults = await Promise.all(
    Array.from({ length: pdf.numPages }, async (_, idx) => {
      const page = await pdf.getPage(idx + 1);
      const tc = await page.getTextContent();
      return tc.items
        .map(item => {
          const anyItem = item as { str?: string; transform?: number[]; width?: number };
          return {
            x: anyItem.transform?.[4] ?? 0,
            y: anyItem.transform?.[5] ?? 0,
            width: anyItem.width ?? 0,
            str: anyItem.str ?? '',
          };
        })
        .filter(n => n.str.trim().length > 0);
    })
  );

  for (const nodes of pageTextResults) {
    extractNodesIntoMatrix(nodes);
  }

  return parseRowsFromStringMatrix(
    allMatrixRows,
    {
      sourceFileName: file.name,
      parserMethod: 'pdf-text',
      originalLoanAmount: metaOriginalLoan,
      openingOutstandingPrincipal: metaOpeningOutstanding,
      rescheduledPrincipal: metaRescheduledPrincipal,
      investmentMade: metaInvestment,
      interval: metaInterval,
      numberOfInstallments: metaNumInst,
      gestationPeriod: metaGestationPeriod,
      disbursementDate: metaDisbDate,
      effectiveDate: metaEffectiveDate ?? metaDisbDate,
      firstInstallmentDate: metaFirstDate,
      expiryDate: metaExpiryDate,
      lastInstallmentMinimized: metaLastMin,
      preparedByNote: metaPreparedByNote,
      annualProfitRatePct: metaAnnualRate,
      statedTotalPrincipal,
      statedTotalProfit,
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- EXCEL & CSV EXTRACTION (MULTI-SHEET & MULTI-FACILITY SAFE) ---------------- //

function looksLikeExcelDateFormat(z?: string): boolean {
  if (!z) return false;
  const ssf =
    (XLSX as unknown as { SSF?: typeof XLSX.SSF; default?: { SSF?: typeof XLSX.SSF } }).SSF ||
    (XLSX as unknown as { default?: { SSF?: typeof XLSX.SSF } }).default?.SSF;
  if (ssf && typeof ssf.is_date === 'function') {
    return ssf.is_date(String(z));
  }
  const stripped = String(z).replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
  return /[dy]/i.test(stripped) && /[m]/i.test(stripped) && !/[#0?]/.test(stripped);
}

function decodeExcelSerialNumber(serial: number): string | null {
  const ssf =
    (XLSX as unknown as { SSF?: typeof XLSX.SSF; default?: { SSF?: typeof XLSX.SSF } }).SSF ||
    (XLSX as unknown as { default?: { SSF?: typeof XLSX.SSF } }).default?.SSF;
  if (ssf && typeof ssf.parse_date_code === 'function') {
    const parsedCode = ssf.parse_date_code(serial);
    if (parsedCode && isValidYMD(parsedCode.y, parsedCode.m, parsedCode.d)) {
      return toISO(parsedCode.y, parsedCode.m, parsedCode.d);
    }
  }
  return parseScheduleDate(serial, 'EXCEL_SERIAL');
}

function buildSpreadsheetStringMatrix(sheet: XLSX.WorkSheet): string[][] {
  const ref = sheet['!ref'];
  if (!ref) return [];
  const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, raw: true, defval: '' });
  const formattedMatrix = XLSX.utils.sheet_to_json<string[]>(sheet, { header: 1, raw: false, defval: '' });

  return rawMatrix.map((row, rIdx) =>
    (row || []).map((cell, cIdx) => {
      const addr = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
      const cellObj = sheet[addr] as XLSX.CellObject | undefined;
      const fmtText = String(formattedMatrix[rIdx]?.[cIdx] ?? '').trim();

      if (cell instanceof Date && !isNaN(cell.getTime())) {
        return toISO(cell.getUTCFullYear(), cell.getUTCMonth() + 1, cell.getUTCDate());
      }
      if (cellObj?.t === 'd' && cellObj.v instanceof Date && !isNaN(cellObj.v.getTime())) {
        return toISO(cellObj.v.getUTCFullYear(), cellObj.v.getUTCMonth() + 1, cellObj.v.getUTCDate());
      }
      if (typeof cell === 'number' && Number.isFinite(cell)) {
        const hasDateNumFmt = Boolean(cellObj?.z && looksLikeExcelDateFormat(String(cellObj.z)));
        const fmtLooksLikeDate =
          /\d{1,4}[-/]\d{1,2}[-/]\d{1,4}/.test(fmtText) ||
          /^\d{1,2}[-\s/][A-Za-z]{3,9}[-\s/,]+\d{2,4}$/.test(fmtText);
        if ((hasDateNumFmt || fmtLooksLikeDate) && cell > 20000 && cell < 90000) {
          const iso = decodeExcelSerialNumber(cell);
          if (iso) return iso;
        }
        return String(cell);
      }
      return String(cell ?? fmtText ?? '').trim();
    })
  );
}

export async function parseRepaymentScheduleSpreadsheet(
  file: File,
  financialYearEnd: string,
  selectedModelYears: number[]
): Promise<ParsedRepaymentSchedule> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { cellDates: false });
  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error(`Workbook "${file.name}" contains no readable sheets.`);
  }
  const isCsv = file.name.toLowerCase().endsWith('.csv');

  const sheetParsedList: ParsedRepaymentSchedule[] = [];
  const metaOnlyCandidates: ParsedRepaymentSchedule['metadata'][] = [];
  for (let sIdx = 0; sIdx < wb.SheetNames.length; sIdx++) {
    const sName = wb.SheetNames[sIdx];
    const sheet = wb.Sheets[sName];
    if (!sheet) continue;
    const stringMatrix = buildSpreadsheetStringMatrix(sheet);

    const parsedSheet = parseRowsFromStringMatrix(
      stringMatrix,
      {
        sourceFileName: file.name,
        parserMethod: isCsv ? 'csv' : 'excel',
        facilityId: `sheet_${sIdx + 1}`,
        facilityName: wb.SheetNames.length > 1 ? sName : undefined,
      },
      financialYearEnd,
      selectedModelYears
    );
    if (parsedSheet.rows.some(r => !r.isDisbursement)) {
      sheetParsedList.push(parsedSheet);
    } else {
      metaOnlyCandidates.push(parsedSheet.metadata);
    }
  }

  if (sheetParsedList.length === 0) {
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    const stringMatrix = firstSheet ? buildSpreadsheetStringMatrix(firstSheet) : [];
    return parseRowsFromStringMatrix(
      stringMatrix,
      {
        sourceFileName: file.name,
        parserMethod: isCsv ? 'csv' : 'excel',
      },
      financialYearEnd,
      selectedModelYears
    );
  }

  if (sheetParsedList.length === 1) {
    const only = sheetParsedList[0];
    if (metaOnlyCandidates.length > 0) {
      const extraMeta: Partial<RepaymentScheduleMetadata> = {};
      for (const m of metaOnlyCandidates) {
        if (m.originalLoanAmount !== undefined && extraMeta.originalLoanAmount === undefined) extraMeta.originalLoanAmount = m.originalLoanAmount;
        if (m.openingOutstandingPrincipal !== undefined && extraMeta.openingOutstandingPrincipal === undefined) extraMeta.openingOutstandingPrincipal = m.openingOutstandingPrincipal;
        if (m.rescheduledPrincipal !== undefined && extraMeta.rescheduledPrincipal === undefined) extraMeta.rescheduledPrincipal = m.rescheduledPrincipal;
        if (m.investmentMade !== undefined && extraMeta.investmentMade === undefined) extraMeta.investmentMade = m.investmentMade;
        if (m.annualProfitRatePct !== undefined && extraMeta.annualProfitRatePct === undefined) extraMeta.annualProfitRatePct = m.annualProfitRatePct;
        if (m.disbursementDate && !extraMeta.disbursementDate) extraMeta.disbursementDate = m.disbursementDate;
        if (m.effectiveDate && !extraMeta.effectiveDate) extraMeta.effectiveDate = m.effectiveDate;
        if (m.firstInstallmentDate && !extraMeta.firstInstallmentDate) extraMeta.firstInstallmentDate = m.firstInstallmentDate;
        if (m.expiryDate && !extraMeta.expiryDate) extraMeta.expiryDate = m.expiryDate;
        if (m.interval && !extraMeta.interval) extraMeta.interval = m.interval;
        if (m.preparedByNote && !extraMeta.preparedByNote) extraMeta.preparedByNote = m.preparedByNote;
      }
      if (Object.keys(extraMeta).length > 0) {
        return rebuildScheduleSummaries(
          only.rows,
          {
            ...only.metadata,
            ...extraMeta,
            sourceFileName: only.metadata.sourceFileName,
            parserMethod: only.metadata.parserMethod,
          },
          financialYearEnd,
          selectedModelYears
        );
      }
    }
    return only;
  }

  // Multi-sheet Excel workbook: each valid sheet represents a separate facility, consolidated cleanly
  const combinedRows: RepaymentInstallmentRow[] = [];
  sheetParsedList.forEach((sp, sIdx) => {
    const fId = sp.metadata.facilityId || `facility_${sIdx + 1}`;
    const fName = sp.metadata.facilityName || wb.SheetNames[sIdx] || `Facility ${sIdx + 1}`;
    sp.rows.forEach((r, rIdx) => {
      combinedRows.push({
        ...r,
        id: `${fId}_inst_${rIdx + 1}`,
        facilityId: r.facilityId && sp.facilities && sp.facilities.length > 1 ? `${fId}_${r.facilityId}` : fId,
        facilityName: r.facilityName && sp.facilities && sp.facilities.length > 1 ? `${fName} - ${r.facilityName}` : fName,
      });
    });
  });

  const sumDefined = (vals: (number | undefined)[]) => {
    const valid = vals.filter((v): v is number => v !== undefined && v > 0);
    return valid.length > 0 ? r2(valid.reduce((a, b) => a + b, 0)) : undefined;
  };

  return rebuildScheduleSummaries(
    combinedRows,
    {
      sourceFileName: file.name,
      parserMethod: 'excel',
      originalLoanAmount: sumDefined(sheetParsedList.map(s => s.metadata.originalLoanAmount)),
      openingOutstandingPrincipal: sumDefined(sheetParsedList.map(s => s.metadata.openingOutstandingPrincipal)),
      rescheduledPrincipal: sumDefined(sheetParsedList.map(s => s.metadata.rescheduledPrincipal ?? s.metadata.investmentMade)),
      investmentMade: sumDefined(sheetParsedList.map(s => s.metadata.investmentMade)),
      disbursementDate: sheetParsedList[0].metadata.disbursementDate,
      effectiveDate: sheetParsedList[0].metadata.effectiveDate ?? sheetParsedList[0].metadata.disbursementDate,
      firstInstallmentDate: sheetParsedList[0].metadata.firstInstallmentDate,
      expiryDate: sheetParsedList[sheetParsedList.length - 1].metadata.expiryDate,
      interval: sheetParsedList[0].metadata.interval,
      annualProfitRatePct: sheetParsedList[0].metadata.annualProfitRatePct,
      dateFormatDetected: sheetParsedList[0].metadata.dateFormatDetected,
      uploadedAt: new Date().toISOString(),
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- TEXT / PASTE FALLBACK PARSER ---------------- //

export function parseRepaymentScheduleText(
  rawText: string,
  financialYearEnd: string,
  selectedModelYears: number[],
  sourceName = 'Manual Schedule Paste'
): ParsedRepaymentSchedule {
  const lines = rawText
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean);

  const matrix = lines.map(line => {
    if (line.includes('\t')) return line.split('\t').map(s => s.trim());
    if (
      line.includes(',') &&
      !line.includes('"') &&
      /^[^,]+:\s*(?:BDT|Tk\.?|USD|EUR|GBP|INR|AED|[৳$€£])?\s*\d[\d,]*(?:\.\d+)?\s*$/i.test(line)
    ) {
      return [line];
    }
    if (line.includes(',')) {
      // Respect quoted numbers like "26,297.85" in CSV
      const cells: string[] = [];
      let cur = '';
      let inQuotes = false;
      for (const ch of line) {
        if (ch === '"') {
          inQuotes = !inQuotes;
        } else if (ch === ',' && !inQuotes) {
          cells.push(cur.trim());
          cur = '';
        } else {
          cur += ch;
        }
      }
      cells.push(cur.trim());
      return cells;
    }
    return line.split(/\s{2,}/).map(s => s.trim());
  });

  return parseRowsFromStringMatrix(
    matrix,
    {
      sourceFileName: sourceName,
      parserMethod: 'manual-paste',
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- SERVER-SIDE GEMINI OCR FALLBACK ---------------- //

interface ServerOcrRow {
  eventType?: string;
  emiDate: string;
  instPrincipal: number;
  instProfit: number;
  gestationPayment?: number;
  overdueGestation?: number;
  overdueProfit?: number;
  balance?: number;
  total?: number;
  isDisbursement?: boolean;
  facilityId?: string;
  facilityName?: string;
}

interface ServerOcrFacility {
  facilityId?: string;
  facilityName?: string;
  originalLoanAmount?: number;
  openingOutstandingPrincipal?: number;
  rescheduledPrincipal?: number;
  investmentMade?: number;
  interval?: string;
  numberOfInstallments?: number;
  gestationPeriod?: string;
  disbursementDate?: string;
  firstInstallmentDate?: string;
  expiryDate?: string;
  annualProfitRatePct?: number;
  statedTotalPrincipal?: number;
  statedTotalProfit?: number;
  rows?: ServerOcrRow[];
}

interface ServerOcrPayload {
  facilityId?: string;
  facilityName?: string;
  originalLoanAmount?: number;
  openingOutstandingPrincipal?: number;
  rescheduledPrincipal?: number;
  rows?: ServerOcrRow[];
  facilities?: ServerOcrFacility[];
  investmentMade?: number;
  interval?: string;
  numberOfInstallments?: number;
  gestationPeriod?: string;
  disbursementDate?: string;
  firstInstallmentDate?: string;
  expiryDate?: string;
  lastInstallmentMinimized?: string;
  annualProfitRatePct?: number;
  statedTotalPrincipal?: number;
  statedTotalProfit?: number;
  error?: string;
}

const serverOcrResponseCache = new Map<string, ServerOcrPayload>();
const serverOcrInFlight = new Map<string, Promise<ServerOcrPayload>>();

function uint8ToBase64(bytes: Uint8Array): string {
  const CHUNK_SIZE = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += CHUNK_SIZE) {
    const slice = bytes.subarray(i, Math.min(i + CHUNK_SIZE, bytes.length));
    parts.push(String.fromCharCode(...slice));
  }
  return btoa(parts.join(''));
}

export async function parseRepaymentScheduleViaServerAI(
  file: File,
  financialYearEnd: string,
  selectedModelYears: number[]
): Promise<ParsedRepaymentSchedule> {
  const mimeType = file.type || (file.name.toLowerCase().endsWith('.pdf') ? 'application/pdf' : 'image/png');
  const fileSig = `${file.name}|${file.size}|${file.lastModified}|${mimeType}`;

  let payload: ServerOcrPayload | undefined = serverOcrResponseCache.get(fileSig);
  if (!payload) {
    let pending = serverOcrInFlight.get(fileSig);
    if (!pending) {
      pending = (async () => {
        const buf = await file.arrayBuffer();
        const base64Data = uint8ToBase64(new Uint8Array(buf));
        const resp = await fetch('/api/repayment-schedule/parse', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            fileName: file.name,
            mimeType,
            base64Data,
          }),
        });
        const data = (await resp.json().catch(() => ({}))) as ServerOcrPayload;
        if (!resp.ok) {
          throw new Error(data?.error || `Server extraction returned status ${resp.status}`);
        }
        return data;
      })().finally(() => {
        serverOcrInFlight.delete(fileSig);
      });
      serverOcrInFlight.set(fileSig, pending);
    }
    payload = await pending;
    if (
      (Array.isArray(payload.rows) && payload.rows.length > 0) ||
      (Array.isArray(payload.facilities) && payload.facilities.some(f => Array.isArray(f.rows) && f.rows.length > 0))
    ) {
      if (serverOcrResponseCache.size >= 16) {
        const oldestKey = serverOcrResponseCache.keys().next().value;
        if (oldestKey) serverOcrResponseCache.delete(oldestKey);
      }
      serverOcrResponseCache.set(fileSig, payload);
    }
  }

  let rawRows: ServerOcrRow[] = Array.isArray(payload.rows) ? [...payload.rows] : [];
  if (rawRows.length === 0 && Array.isArray(payload.facilities) && payload.facilities.length > 0) {
    payload.facilities.forEach((fac, idx) => {
      const fId = fac.facilityId || `facility_${idx + 1}`;
      const fName = fac.facilityName || `Facility ${idx + 1}`;
      for (const r of fac.rows || []) {
        rawRows.push({
          ...r,
          facilityId: r.facilityId || fId,
          facilityName: r.facilityName || fName,
        });
      }
    });
  } else if (Array.isArray(payload.facilities) && payload.facilities.length > 1) {
    // If payload includes facility-specific rows, prefer structured facilities when row counts match
    const facRows: ServerOcrRow[] = [];
    payload.facilities.forEach((fac, idx) => {
      const fId = fac.facilityId || `facility_${idx + 1}`;
      const fName = fac.facilityName || `Facility ${idx + 1}`;
      for (const r of fac.rows || []) {
        facRows.push({
          ...r,
          facilityId: r.facilityId || fId,
          facilityName: r.facilityName || fName,
        });
      }
    });
    if (facRows.length >= rawRows.length) {
      rawRows = facRows;
    }
  }

  const detectedFmt = detectSlashDateFormat(
    rawRows.map(r => r.emiDate).filter(Boolean),
    payload.interval
  );

  let repCount = 0;
  const rows: RepaymentInstallmentRow[] = rawRows
    .map((r, i) => {
      const iso = parseScheduleDate(r.emiDate, detectedFmt);
      if (!iso) return null;
      const isDisb = Boolean(r.isDisbursement) || /disburs/i.test(r.eventType || '');
      if (!isDisb) repCount += 1;
      const p = r2(parseScheduleNumber(r.instPrincipal));
      const pr = r2(parseScheduleNumber(r.instProfit));
      const g = r2(parseScheduleNumber(r.gestationPayment ?? 0));
      const og = r2(parseScheduleNumber(r.overdueGestation ?? 0));
      const op = r2(parseScheduleNumber(r.overdueProfit ?? 0));
      const bal = r2(parseScheduleNumber(r.balance ?? 0));
      const tot = r.total ? r2(parseScheduleNumber(r.total)) : r2(p + pr + g + og + op);
      return {
        id: `ai_inst_${i + 1}`,
        installmentNo: isDisb ? 0 : repCount,
        eventType: r.eventType || (isDisb ? 'Disbursement' : `Repayment ${repCount}`),
        emiDateRaw: r.emiDate,
        emiDateISO: iso,
        financialYear: getFinancialYearForDate(iso, financialYearEnd),
        instPrincipal: p,
        instProfit: pr,
        gestationPayment: g,
        overdueGestation: og,
        overdueProfit: op,
        balance: bal,
        totalInstallment: tot,
        isDisbursement: isDisb,
        facilityId: r.facilityId || payload.facilityId,
        facilityName: r.facilityName || payload.facilityName,
      };
    })
    .filter((x): x is NonNullable<typeof x> => x !== null);

  const originalLoanAmount =
    payload.originalLoanAmount !== undefined ? parseScheduleNumber(payload.originalLoanAmount) : undefined;
  const openingOutstandingPrincipal =
    payload.openingOutstandingPrincipal !== undefined
      ? parseScheduleNumber(payload.openingOutstandingPrincipal)
      : undefined;
  const rescheduledPrincipal =
    payload.rescheduledPrincipal !== undefined ? parseScheduleNumber(payload.rescheduledPrincipal) : undefined;
  const investmentMade =
    payload.investmentMade !== undefined
      ? parseScheduleNumber(payload.investmentMade)
      : rescheduledPrincipal;

  return rebuildScheduleSummaries(
    rows,
    {
      sourceFileName: file.name,
      parserMethod: 'gemini-ocr',
      facilityId: payload.facilityId,
      facilityName: payload.facilityName,
      originalLoanAmount,
      openingOutstandingPrincipal,
      rescheduledPrincipal,
      investmentMade,
      interval: payload.interval,
      numberOfInstallments: payload.numberOfInstallments,
      gestationPeriod: payload.gestationPeriod,
      disbursementDate: payload.disbursementDate,
      effectiveDate: payload.disbursementDate,
      firstInstallmentDate: payload.firstInstallmentDate,
      expiryDate: payload.expiryDate,
      lastInstallmentMinimized: payload.lastInstallmentMinimized,
      annualProfitRatePct: payload.annualProfitRatePct !== undefined ? parseScheduleNumber(payload.annualProfitRatePct) : undefined,
      statedTotalPrincipal: payload.statedTotalPrincipal ? parseScheduleNumber(payload.statedTotalPrincipal) : undefined,
      statedTotalProfit: payload.statedTotalProfit ? parseScheduleNumber(payload.statedTotalProfit) : undefined,
      dateFormatDetected: detectedFmt,
      uploadedAt: new Date().toISOString(),
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- UNIFIED UPLOAD ORCHESTRATOR WITH SAFE VALIDATION ---------------- //

function assertValidUploadedSchedule(parsed: ParsedRepaymentSchedule, fileName: string): ParsedRepaymentSchedule {
  const repCount = parsed.rows.filter(r => !r.isDisbursement).length;
  if (!parsed.isValid || repCount === 0) {
    const detail =
      parsed.validationErrors[0] ||
      'No valid repayment installment rows containing Date, Principal, and Profit/Interest could be extracted.';
    throw new Error(`Invalid or unrecognized repayment schedule in "${fileName}": ${detail}`);
  }
  return {
    ...parsed,
    metadata: {
      ...parsed.metadata,
      sourceFileName: parsed.metadata.sourceFileName || fileName,
      isDefaultAttachedSchedule: false,
      uploadedAt: parsed.metadata.uploadedAt || new Date().toISOString(),
    },
  };
}

export async function parseUploadedRepaymentSchedule(
  file: File,
  financialYearEnd: string,
  selectedModelYears: number[]
): Promise<ParsedRepaymentSchedule> {
  if (!file || file.size === 0) {
    throw new Error(`Uploaded file "${file?.name || 'file'}" is empty (0 bytes).`);
  }
  const lower = file.name.toLowerCase();

  if (lower.endsWith('.xlsx') || lower.endsWith('.xls') || lower.endsWith('.csv')) {
    const parsed = await parseRepaymentScheduleSpreadsheet(file, financialYearEnd, selectedModelYears);
    return assertValidUploadedSchedule(parsed, file.name);
  }

  if (lower.endsWith('.txt')) {
    const txt = await file.text();
    const parsed = parseRepaymentScheduleText(txt, financialYearEnd, selectedModelYears, file.name);
    return assertValidUploadedSchedule(parsed, file.name);
  }

  if (lower.endsWith('.pdf')) {
    let pdfErrMsg: string | null = null;
    try {
      const pdfParsed = await parseRepaymentSchedulePDF(file, financialYearEnd, selectedModelYears);
      if (pdfParsed.isValid && pdfParsed.rows.some(r => !r.isDisbursement)) {
        return assertValidUploadedSchedule(pdfParsed, file.name);
      }
      pdfErrMsg = pdfParsed.validationErrors[0] || 'No selectable table columns detected in PDF text layer.';
    } catch (pdfErr) {
      pdfErrMsg = pdfErr instanceof Error ? pdfErr.message : String(pdfErr);
    }

    // Scanned PDF fallback via server Gemini endpoint
    try {
      const aiParsed = await parseRepaymentScheduleViaServerAI(file, financialYearEnd, selectedModelYears);
      return assertValidUploadedSchedule(aiParsed, file.name);
    } catch (serverErr) {
      const serverMsg = serverErr instanceof Error ? serverErr.message : String(serverErr);
      throw new Error(
        `Unable to extract repayment schedule rows from PDF "${file.name}". Text extraction: ${pdfErrMsg}. AI OCR fallback: ${serverMsg}. Upload an Excel/CSV file or use the Paste Schedule Table fallback below.`
      );
    }
  }

  if (/\.(png|jpe?g|webp)$/i.test(lower)) {
    const aiParsed = await parseRepaymentScheduleViaServerAI(file, financialYearEnd, selectedModelYears);
    return assertValidUploadedSchedule(aiParsed, file.name);
  }

  throw new Error(
    `Unsupported file type for "${file.name}". Please upload PDF, Excel (.xlsx/.xls), CSV, TXT, or Image (.png/.jpg/.webp), or paste table data using the safe fallback.`
  );
}

// ---------------- ATTACHED CLIENT ABABIL SCHEDULE (60 INSTALLMENTS, 2027-2032) ---------------- //

const ABABIL_ATTACHED_ROWS: [string, string, number, number, number, number][] = [
  ['Disbursement', '01/01/2027', 0, 0, 2430778.97, 0],
  ['Repayment 1', '01/02/2027', 26297.85, 32444.15, 2404481.12, 58742.00],
  ['Repayment 2', '01/03/2027', 29754.64, 28987.36, 2374726.48, 58742.00],
  ['Repayment 3', '01/04/2027', 27046.00, 31696.00, 2347680.48, 58742.00],
  ['Repayment 4', '01/05/2027', 28417.79, 30324.21, 2319262.69, 58742.00],
  ['Repayment 5', '01/06/2027', 27786.29, 30955.71, 2291476.40, 58742.00],
  ['Repayment 6', '01/07/2027', 29143.76, 29598.24, 2262332.64, 58742.00],
  ['Repayment 7', '01/08/2027', 28546.14, 30195.86, 2233786.50, 58742.00],
  ['Repayment 8', '01/09/2027', 28927.16, 29814.84, 2204859.34, 58742.00],
  ['Repayment 9', '01/10/2027', 30262.57, 28479.43, 2174596.77, 58742.00],
  ['Repayment 10', '01/11/2027', 29717.17, 29024.83, 2144879.60, 58742.00],
  ['Repayment 11', '01/12/2027', 31037.31, 27704.69, 2113842.29, 58742.00],
  ['Repayment 12', '01/01/2028', 30528.08, 28213.92, 2083314.21, 58742.00],
  ['Repayment 13', '01/02/2028', 30935.54, 27806.46, 2052378.67, 58742.00],
  ['Repayment 14', '01/03/2028', 33115.77, 25626.23, 2019262.90, 58742.00],
  ['Repayment 15', '01/04/2028', 31790.45, 26951.55, 1987472.45, 58742.00],
  ['Repayment 16', '01/05/2028', 33070.48, 25671.52, 1954401.97, 58742.00],
  ['Repayment 17', '01/06/2028', 32656.16, 26085.84, 1921745.81, 58742.00],
  ['Repayment 18', '01/07/2028', 33919.45, 24822.55, 1887826.36, 58742.00],
  ['Repayment 19', '01/08/2028', 33544.76, 25197.24, 1854281.60, 58742.00],
  ['Repayment 20', '01/09/2028', 33992.49, 24749.51, 1820289.11, 58742.00],
  ['Repayment 21', '01/10/2028', 35229.93, 23512.07, 1785059.18, 58742.00],
  ['Repayment 22', '01/11/2028', 34916.42, 23825.58, 1750142.76, 58742.00],
  ['Repayment 23', '01/12/2028', 36135.99, 22606.01, 1714006.77, 58742.00],
  ['Repayment 24', '01/01/2029', 35864.77, 22877.23, 1678142.00, 58742.00],
  ['Repayment 25', '01/02/2029', 36343.47, 22398.53, 1641798.53, 58742.00],
  ['Repayment 26', '01/03/2029', 38949.21, 19792.79, 1602849.32, 58742.00],
  ['Repayment 27', '01/04/2029', 37348.41, 21393.59, 1565500.91, 58742.00],
  ['Repayment 28', '01/05/2029', 38520.95, 20221.05, 1526979.96, 58742.00],
  ['Repayment 29', '01/06/2029', 38361.06, 20380.94, 1488618.90, 58742.00],
  ['Repayment 30', '01/07/2029', 39514.01, 19227.99, 1449104.89, 58742.00],
  ['Repayment 31', '01/08/2029', 39400.48, 19341.52, 1409704.41, 58742.00],
  ['Repayment 32', '01/09/2029', 39926.36, 18815.64, 1369778.05, 58742.00],
  ['Repayment 33', '01/10/2029', 41049.03, 17692.97, 1328729.02, 58742.00],
  ['Repayment 34', '01/11/2029', 41007.16, 17734.84, 1287721.86, 58742.00],
  ['Repayment 35', '01/12/2029', 42108.93, 16633.07, 1245612.93, 58742.00],
  ['Repayment 36', '01/01/2030', 42116.53, 16625.47, 1203496.40, 58742.00],
  ['Repayment 37', '01/02/2030', 42678.67, 16063.33, 1160817.73, 58742.00],
  ['Repayment 38', '01/03/2030', 44747.70, 13994.30, 1116070.03, 58742.00],
  ['Repayment 39', '01/04/2030', 43845.57, 14896.43, 1072224.46, 58742.00],
  ['Repayment 40', '01/05/2030', 44892.43, 13849.57, 1027332.03, 58742.00],
  ['Repayment 41', '01/06/2030', 45029.97, 13712.03, 982302.06, 58742.00],
  ['Repayment 42', '01/07/2030', 46053.93, 12688.07, 936248.13, 58742.00],
  ['Repayment 43', '01/08/2030', 46245.69, 12496.31, 890002.44, 58742.00],
  ['Repayment 44', '01/09/2030', 46862.94, 11879.06, 843139.50, 58742.00],
  ['Repayment 45', '01/10/2030', 47851.45, 10890.55, 795288.05, 58742.00],
  ['Repayment 46', '01/11/2030', 48127.11, 10614.89, 747160.94, 58742.00],
  ['Repayment 47', '01/12/2030', 49091.17, 9650.83, 698069.77, 58742.00],
  ['Repayment 48', '01/01/2031', 49424.71, 9317.29, 648645.06, 58742.00],
  ['Repayment 49', '01/02/2031', 50084.39, 8657.61, 598560.67, 58742.00],
  ['Repayment 50', '01/03/2031', 51526.02, 7215.98, 547034.65, 58742.00],
  ['Repayment 51', '01/04/2031', 51440.61, 7301.39, 495594.04, 58742.00],
  ['Repayment 52', '01/05/2031', 52340.58, 6401.42, 443253.46, 58742.00],
  ['Repayment 53', '01/06/2031', 52825.80, 5916.20, 390427.66, 58742.00],
  ['Repayment 54', '01/07/2031', 53698.98, 5043.02, 336728.68, 58742.00],
  ['Repayment 55', '01/08/2031', 54247.61, 4494.39, 282481.07, 58742.00],
  ['Repayment 56', '01/09/2031', 54971.66, 3770.34, 227509.41, 58742.00],
  ['Repayment 57', '01/10/2031', 55803.34, 2938.66, 171706.07, 58742.00],
  ['Repayment 58', '01/11/2031', 56450.20, 2291.80, 115255.87, 58742.00],
  ['Repayment 59', '01/12/2031', 57253.28, 1488.72, 58002.59, 58742.00],
  ['Repayment 60', '01/01/2032', 58002.59, 773.41, 0.00, 58776.00],
];

export function getAttachedReferenceRepaymentSchedule(
  financialYearEnd = '31 December',
  selectedModelYears: number[] = []
): ParsedRepaymentSchedule {
  const rows: RepaymentInstallmentRow[] = ABABIL_ATTACHED_ROWS.map(([eventType, dateRaw, p, pr, bal, tot], idx) => {
    const isDisb = eventType === 'Disbursement';
    const iso = parseScheduleDate(dateRaw, 'DD/MM/YYYY')!;
    return {
      id: `ababil_${idx}`,
      installmentNo: isDisb ? 0 : idx,
      eventType,
      emiDateRaw: dateRaw,
      emiDateISO: iso,
      financialYear: getFinancialYearForDate(iso, financialYearEnd),
      instPrincipal: p,
      instProfit: pr,
      gestationPayment: 0,
      overdueGestation: 0,
      overdueProfit: 0,
      balance: bal,
      totalInstallment: tot,
      isDisbursement: isDisb,
    };
  });

  return rebuildScheduleSummaries(
    rows,
    {
      sourceFileName: 'Repayment_Schedule_ABABIL_Reference.pdf',
      parserMethod: 'ababil-reference',
      investmentMade: 2430778.97,
      interval: 'Monthly',
      numberOfInstallments: 96,
      gestationPeriod: '0 Days',
      disbursementDate: '01/01/2027',
      firstInstallmentDate: '01/01/2027',
      expiryDate: '01/01/2032',
      lastInstallmentMinimized: 'No',
      preparedByNote: 'Prepared By : ABABIL, Developed By : Millennium Information Solution Limited',
      statedTotalPrincipal: 2430778.97,
      statedTotalProfit: 1093775.03,
      dateFormatDetected: 'DD/MM/YYYY',
      uploadedAt: new Date().toISOString(),
      isDefaultAttachedSchedule: true,
    },
    financialYearEnd,
    selectedModelYears
  );
}

// ---------------- AI-BASED PERIOD-WISE REPAYMENT SCHEDULE ANALYSIS CLIENT ---------------- //

const aiPeriodAnalysisCache = new Map<string, AIPeriodWiseScheduleAnalysis>();
const aiPeriodAnalysisInFlight = new Map<string, Promise<AIPeriodWiseScheduleAnalysis>>();

export async function analyzeRepaymentSchedulePeriodWiseViaAI(
  schedule: ParsedRepaymentSchedule,
  financialYearEnd: string,
  options?: { signal?: AbortSignal }
): Promise<AIPeriodWiseScheduleAnalysis> {
  const fyEnd = normalizePeriodFyEnd(financialYearEnd);
  const includePre = Boolean(schedule.includePreEffectiveRows);
  const sig = buildScheduleRowsSignature(schedule.rows, fyEnd, includePre);

  const cached = aiPeriodAnalysisCache.get(sig);
  if (cached) {
    return cached;
  }

  let pending = aiPeriodAnalysisInFlight.get(sig);
  if (!pending) {
    pending = (async () => {
      const resp = await fetch('/api/repayment-schedule/analyze-period-wise', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          financialYearEnd: fyEnd,
          includePreEffectiveRows: includePre,
          effectiveDateISO: schedule.metadata.effectiveDateISO,
          sourceFileName: schedule.metadata.sourceFileName,
          interval: schedule.metadata.interval,
          rows: schedule.rows.map(r => ({
            installmentNo: r.installmentNo,
            emiDateRaw: r.emiDateRaw,
            emiDateISO: r.emiDateISO,
            instPrincipal: r.instPrincipal,
            instProfit: r.instProfit,
            balance: r.balance,
            isDisbursement: Boolean(r.isDisbursement),
            isPreEffectiveDate: Boolean(r.isPreEffectiveDate),
            facilityId: r.facilityId,
            facilityName: r.facilityName,
          })),
        }),
        signal: options?.signal,
      });

      const data = (await resp.json().catch(() => ({}))) as AIPeriodWiseScheduleAnalysis & {
        error?: string;
        retryable?: boolean;
      };
      if (!resp.ok || !Array.isArray(data.periodAllocations)) {
        const err = new Error(
          data?.error || `AI Period-Wise Schedule Analysis returned HTTP ${resp.status}.`
        ) as Error & { status?: number; retryable?: boolean };
        err.status = resp.status;
        err.retryable = Boolean(data?.retryable);
        throw err;
      }

      if (aiPeriodAnalysisCache.size >= 24) {
        const oldestKey = aiPeriodAnalysisCache.keys().next().value;
        if (oldestKey) aiPeriodAnalysisCache.delete(oldestKey);
      }
      aiPeriodAnalysisCache.set(sig, data);
      return data;
    })().finally(() => {
      aiPeriodAnalysisInFlight.delete(sig);
    });

    aiPeriodAnalysisInFlight.set(sig, pending);
  }

  return await pending;
}

export function applyAIPeriodAnalysisToSchedule(
  schedule: ParsedRepaymentSchedule,
  analysis: AIPeriodWiseScheduleAnalysis
): ParsedRepaymentSchedule {
  const scheduleFyEnd = normalizeScheduleFyEnd(schedule.financialYearEnd || analysis.financialYearEnd);
  if (analysis.financialYearEnd !== scheduleFyEnd) {
    return schedule;
  }
  const currentSig = buildScheduleRowsSignature(
    schedule.rows,
    scheduleFyEnd,
    Boolean(schedule.includePreEffectiveRows)
  );
  if (analysis.rowsSignature !== currentSig) {
    return schedule;
  }

  const byFy = new Map(analysis.periodAllocations.map(p => [p.financialYear, p]));
  const updatedAnnualSummaries = schedule.annualSummaries.map(s => {
    const aiYr = byFy.get(s.financialYear);
    if (!aiYr) return s;
    const totalPrincipal = r2(aiYr.cumulativeInstPrincipal);
    const totalProfit = r2(aiYr.cumulativeInstProfit);
    const extraFees = r2((s.totalGestationPayment ?? 0) + (s.totalOverdueGestation ?? 0) + (s.totalOverdueProfit ?? 0));
    return {
      ...s,
      fyStartDateISO: aiYr.fyStartDateISO,
      fyEndDateISO: aiYr.fyEndDateISO,
      periodLabel: aiYr.periodLabel,
      installmentCount: aiYr.installmentCount,
      totalPrincipal,
      totalProfit,
      totalDebtService: r2(totalPrincipal + totalProfit + extraFees),
    };
  });

  return {
    ...schedule,
    annualSummaries: updatedAnnualSummaries,
    grandTotalPrincipal: analysis.grandTotalPrincipal,
    grandTotalProfit: analysis.grandTotalProfit,
    aiPeriodAnalysis: analysis,
  };
}

