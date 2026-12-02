import {
  AIPeriodWiseAllocationYear,
  FinancialYearEndOption,
} from '../types/financial';

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;

export interface CompactScheduleRowInput {
  installmentNo: number;
  emiDateRaw?: string;
  emiDateISO: string;
  instPrincipal: number;
  instProfit: number;
  balance?: number;
  isDisbursement?: boolean;
  isPreEffectiveDate?: boolean;
  facilityId?: string;
  facilityName?: string;
}

export function normalizePeriodFyEnd(financialYearEnd?: string): FinancialYearEndOption {
  return /june|jun|\b06\b/i.test(financialYearEnd || '') ? 'June 30' : 'December 31';
}

export function getPeriodBoundsISO(
  fy: number,
  financialYearEnd?: string
): { fyStartDateISO: string; fyEndDateISO: string; periodLabel: string } {
  const normalized = normalizePeriodFyEnd(financialYearEnd);
  if (normalized === 'June 30') {
    return {
      fyStartDateISO: `${fy - 1}-07-01`,
      fyEndDateISO: `${fy}-06-30`,
      periodLabel: `01.07.${fy - 1} – 30.06.${fy}`,
    };
  }
  return {
    fyStartDateISO: `${fy}-01-01`,
    fyEndDateISO: `${fy}-12-31`,
    periodLabel: `01.01.${fy} – 31.12.${fy}`,
  };
}

/**
 * Strictly maps an actual installment payment date (YYYY-MM-DD) to its reporting FY:
 * - June 30: (FY-1)-07-01 through FY-06-30
 * - December 31: FY-01-01 through FY-12-31
 */
export function getPeriodFYForDateISO(dateISO: string, financialYearEnd?: string): number {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec((dateISO || '').trim());
  if (!m) return new Date().getFullYear();
  const yr = Number(m[1]);
  const mo = Number(m[2]);
  if (!Number.isInteger(yr) || !Number.isInteger(mo)) return new Date().getFullYear();
  const normalized = normalizePeriodFyEnd(financialYearEnd);
  if (normalized === 'June 30') {
    return mo >= 7 ? yr + 1 : yr;
  }
  return yr;
}

export function buildScheduleRowsSignature(
  rows: CompactScheduleRowInput[],
  financialYearEnd?: string,
  includePreEffectiveRows = false
): string {
  const fyEnd = normalizePeriodFyEnd(financialYearEnd);
  const compactRows = rows
    .filter(r => !r.isDisbursement && /^\d{4}-\d{2}-\d{2}$/.test(r.emiDateISO || ''))
    .map(
      r =>
        `${r.installmentNo}|${r.emiDateISO}|${r2(Number(r.instPrincipal) || 0)}|${r2(
          Number(r.instProfit) || 0
        )}|${r.isPreEffectiveDate ? 1 : 0}|${r.facilityId || ''}`
    );
  return `${fyEnd}::pre=${includePreEffectiveRows ? 1 : 0}::${compactRows.join(';')}`;
}

export interface DeterministicPeriodWiseResult {
  financialYearEnd: FinancialYearEndOption;
  rowsSignature: string;
  preEffectiveExcludedCount: number;
  grandTotalPrincipal: number;
  grandTotalProfit: number;
  periodAllocations: AIPeriodWiseAllocationYear[];
}

export function computeDeterministicPeriodWiseAllocations(params: {
  rows: CompactScheduleRowInput[];
  financialYearEnd?: string;
  includePreEffectiveRows?: boolean;
}): DeterministicPeriodWiseResult {
  const fyEnd = normalizePeriodFyEnd(params.financialYearEnd);
  const includePre = Boolean(params.includePreEffectiveRows);
  const rowsSignature = buildScheduleRowsSignature(params.rows, fyEnd, includePre);

  const validRepRows = params.rows.filter(
    r => !r.isDisbursement && /^\d{4}-\d{2}-\d{2}$/.test(r.emiDateISO || '')
  );
  const preEffectiveExcludedCount = includePre
    ? 0
    : validRepRows.filter(r => Boolean(r.isPreEffectiveDate)).length;

  const activeRows = validRepRows
    .filter(r => includePre || !r.isPreEffectiveDate)
    .slice()
    .sort((a, b) => a.emiDateISO.localeCompare(b.emiDateISO) || a.installmentNo - b.installmentNo);

  const byFy = new Map<
    number,
    {
      installmentCount: number;
      firstPaymentDateISO: string;
      lastPaymentDateISO: string;
      cumulativeInstPrincipal: number;
      cumulativeInstProfit: number;
      lastClosingByFacility: Map<string, number>;
      closingBalanceSingle: number;
      facilityIds: Set<string>;
    }
  >();

  for (const r of activeRows) {
    const fy = getPeriodFYForDateISO(r.emiDateISO, fyEnd);
    const bounds = getPeriodBoundsISO(fy, fyEnd);
    if (r.emiDateISO < bounds.fyStartDateISO || r.emiDateISO > bounds.fyEndDateISO) {
      continue;
    }

    let bucket = byFy.get(fy);
    if (!bucket) {
      bucket = {
        installmentCount: 0,
        firstPaymentDateISO: r.emiDateISO,
        lastPaymentDateISO: r.emiDateISO,
        cumulativeInstPrincipal: 0,
        cumulativeInstProfit: 0,
        lastClosingByFacility: new Map<string, number>(),
        closingBalanceSingle: 0,
        facilityIds: new Set<string>(),
      };
      byFy.set(fy, bucket);
    }

    bucket.installmentCount += 1;
    if (r.emiDateISO < bucket.firstPaymentDateISO) bucket.firstPaymentDateISO = r.emiDateISO;
    if (r.emiDateISO > bucket.lastPaymentDateISO) bucket.lastPaymentDateISO = r.emiDateISO;
    bucket.cumulativeInstPrincipal = r2(bucket.cumulativeInstPrincipal + Math.max(0, Number(r.instPrincipal) || 0));
    bucket.cumulativeInstProfit = r2(bucket.cumulativeInstProfit + Math.max(0, Number(r.instProfit) || 0));

    const bal = Math.max(0, r2(Number(r.balance) || 0));
    const facKey = r.facilityId || 'facility_1';
    bucket.facilityIds.add(facKey);
    bucket.lastClosingByFacility.set(facKey, bal);
    bucket.closingBalanceSingle = bal;
  }

  const sortedYears = Array.from(byFy.keys()).sort((a, b) => a - b);
  const allFacilityIds = new Set(activeRows.map(r => r.facilityId || 'facility_1'));
  const isMultiFacility = allFacilityIds.size > 1;
  const latestFacilityClosing = new Map<string, number>();

  const periodAllocations: AIPeriodWiseAllocationYear[] = sortedYears.map(fy => {
    const bucket = byFy.get(fy)!;
    const bounds = getPeriodBoundsISO(fy, fyEnd);
    let closingBalance = bucket.closingBalanceSingle;

    if (isMultiFacility) {
      for (const [facId, bal] of bucket.lastClosingByFacility.entries()) {
        latestFacilityClosing.set(facId, bal);
      }
      closingBalance = r2(
        Array.from(latestFacilityClosing.values()).reduce((sum, v) => sum + v, 0)
      );
    }

    return {
      financialYear: fy,
      fyStartDateISO: bounds.fyStartDateISO,
      fyEndDateISO: bounds.fyEndDateISO,
      periodLabel: bounds.periodLabel,
      installmentCount: bucket.installmentCount,
      firstPaymentDateISO: bucket.firstPaymentDateISO,
      lastPaymentDateISO: bucket.lastPaymentDateISO,
      cumulativeInstPrincipal: bucket.cumulativeInstPrincipal,
      cumulativeInstProfit: bucket.cumulativeInstProfit,
      closingBalance,
    };
  });

  const grandTotalPrincipal = r2(
    periodAllocations.reduce((s, p) => s + p.cumulativeInstPrincipal, 0)
  );
  const grandTotalProfit = r2(
    periodAllocations.reduce((s, p) => s + p.cumulativeInstProfit, 0)
  );

  return {
    financialYearEnd: fyEnd,
    rowsSignature,
    preEffectiveExcludedCount,
    grandTotalPrincipal,
    grandTotalProfit,
    periodAllocations,
  };
}

export interface ReconcilePeriodWiseAIResult {
  valid: boolean;
  rejectionReason?: string;
  methodologySummary: string;
  periodAllocations: AIPeriodWiseAllocationYear[];
  warnings: string[];
  grandTotalPrincipal: number;
  grandTotalProfit: number;
}

export function reconcileAndValidatePeriodWiseAIPlan(params: {
  aiPayload: {
    methodologySummary?: unknown;
    periodAllocations?: unknown;
  };
  deterministic: DeterministicPeriodWiseResult;
}): ReconcilePeriodWiseAIResult {
  const { aiPayload, deterministic } = params;
  const warnings: string[] = [];

  if (!aiPayload || typeof aiPayload !== 'object') {
    return {
      valid: false,
      rejectionReason: 'AI payload is not an object.',
      methodologySummary: '',
      periodAllocations: [],
      warnings,
      grandTotalPrincipal: 0,
      grandTotalProfit: 0,
    };
  }

  const rawPeriods = Array.isArray(aiPayload.periodAllocations) ? aiPayload.periodAllocations : [];
  if (rawPeriods.length === 0 && deterministic.periodAllocations.length > 0) {
    return {
      valid: false,
      rejectionReason: 'AI returned zero periodAllocations.',
      methodologySummary: '',
      periodAllocations: [],
      warnings,
      grandTotalPrincipal: 0,
      grandTotalProfit: 0,
    };
  }

  const aiByYear = new Map<number, Record<string, unknown>>();
  for (const item of rawPeriods) {
    if (!item || typeof item !== 'object') continue;
    const obj = item as Record<string, unknown>;
    const yr = Math.trunc(Number(obj.financialYear));
    if (Number.isInteger(yr) && yr >= 1990 && yr <= 2100) {
      aiByYear.set(yr, obj);
    }
  }

  const missingYears = deterministic.periodAllocations
    .filter(d => !aiByYear.has(d.financialYear))
    .map(d => d.financialYear);

  if (missingYears.length > 0) {
    return {
      valid: false,
      rejectionReason: `AI response omitted required financial year(s): ${missingYears.join(', ')}.`,
      methodologySummary: '',
      periodAllocations: [],
      warnings,
      grandTotalPrincipal: 0,
      grandTotalProfit: 0,
    };
  }

  const reconciledPeriods: AIPeriodWiseAllocationYear[] = [];
  for (const det of deterministic.periodAllocations) {
    const aiRow = aiByYear.get(det.financialYear)!;
    const aiPrin = Number(aiRow.cumulativeInstPrincipal);
    const aiProf = Number(aiRow.cumulativeInstProfit);
    const aiCnt = aiRow.installmentCount !== undefined ? Math.trunc(Number(aiRow.installmentCount)) : det.installmentCount;

    if (!Number.isFinite(aiPrin) || !Number.isFinite(aiProf) || aiPrin < 0 || aiProf < 0) {
      return {
        valid: false,
        rejectionReason: `AI returned invalid negative or non-numeric amounts for FY ${det.financialYear}.`,
        methodologySummary: '',
        periodAllocations: [],
        warnings,
        grandTotalPrincipal: 0,
        grandTotalProfit: 0,
      };
    }

    const prinDiff = Math.abs(r2(aiPrin) - det.cumulativeInstPrincipal);
    const profDiff = Math.abs(r2(aiProf) - det.cumulativeInstProfit);
    const cntDiff = Number.isFinite(aiCnt) && aiCnt !== det.installmentCount;

    if (prinDiff > 1.0) {
      warnings.push(
        `FY ${det.financialYear}: AI Inst. Principal (${r2(aiPrin).toLocaleString()}) harmonized to exact date-bounded schedule sum (${det.cumulativeInstPrincipal.toLocaleString()}).`
      );
    }
    if (profDiff > 1.0) {
      warnings.push(
        `FY ${det.financialYear}: AI Inst. Profit (${r2(aiProf).toLocaleString()}) harmonized to exact date-bounded schedule sum (${det.cumulativeInstProfit.toLocaleString()}).`
      );
    }
    if (cntDiff) {
      warnings.push(
        `FY ${det.financialYear}: AI installment count (${aiCnt}) harmonized to exact period count (${det.installmentCount}).`
      );
    }

    const reasoningRaw =
      typeof aiRow.reasoning === 'string' && aiRow.reasoning.trim().length > 0
        ? aiRow.reasoning.trim()
        : `${det.installmentCount} installment(s) strictly between ${det.firstPaymentDateISO} and ${det.lastPaymentDateISO} mapped to FY ${det.financialYear} (${det.periodLabel}).`;

    reconciledPeriods.push({
      financialYear: det.financialYear,
      fyStartDateISO: det.fyStartDateISO,
      fyEndDateISO: det.fyEndDateISO,
      periodLabel: det.periodLabel,
      installmentCount: det.installmentCount,
      firstPaymentDateISO: det.firstPaymentDateISO,
      lastPaymentDateISO: det.lastPaymentDateISO,
      cumulativeInstPrincipal: det.cumulativeInstPrincipal,
      cumulativeInstProfit: det.cumulativeInstProfit,
      closingBalance: det.closingBalance,
      reasoning: reasoningRaw,
    });
  }

  const rawSummary =
    typeof aiPayload.methodologySummary === 'string' && aiPayload.methodologySummary.trim().length > 10
      ? aiPayload.methodologySummary.trim()
      : `AI-verified payment-date allocation under ${deterministic.financialYearEnd} reporting boundaries: Inst. Profit mapped to Financial Expenses and Inst. Principal mapped to Repayment of Borrowings & Financing.`;

  return {
    valid: true,
    methodologySummary: rawSummary,
    periodAllocations: reconciledPeriods,
    warnings,
    grandTotalPrincipal: deterministic.grandTotalPrincipal,
    grandTotalProfit: deterministic.grandTotalProfit,
  };
}
