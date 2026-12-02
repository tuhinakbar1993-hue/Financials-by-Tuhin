import { AILoanAdjustmentYearPlan } from '../types/financial';

export interface DeterministicLoanSummaryInput {
  financialYear: number;
  installmentCount: number;
  disbursementAmount: number;
  totalPrincipal: number;
  totalProfit: number;
  closingBalance: number;
}

export interface DeterministicModelYearInput {
  year: number;
  isProjected: boolean;
  fyStartDateISO: string;
  fyEndDateISO: string;
  fyTotalDays: number;
  existingLongTermBorrowings: number;
  existingShortTermBorrowings: number;
  existingFinanceCost: number;
  existingRepaymentOfBorrowings: number;
  existingSalesRevenue?: number;
}

export interface DeterministicLoanAdjustmentInput {
  financialYearEnd: string;
  applicableInterestRatePct: number;
  investmentAmount: number;
  openingOutstandingPrincipal: number;
  originalLoanAmount: number;
  disbursementDateRaw?: string;
  effectiveDateISO?: string;
  grandTotalPrincipal: number;
  grandTotalProfit: number;
  annualSummaries: DeterministicLoanSummaryInput[];
  modelYears: DeterministicModelYearInput[];
}

export interface DeterministicLoanAdjustmentPlan {
  investmentAmount: number;
  openingOutstandingPrincipal: number;
  disbursementDateISO: string;
  reportingYearEnd: string;
  applicableInterestRatePct: number;
  isFinalProjectedYearNil: boolean;
  methodologySummary: string;
  years: AILoanAdjustmentYearPlan[];
}

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;

function parseISODateUTC(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, (m || 1) - 1, d || 1));
}

function addDaysISO(iso: string, days: number): string {
  const dt = parseISODateUTC(iso);
  dt.setUTCDate(dt.getUTCDate() + days);
  return dt.toISOString().slice(0, 10);
}

function daysBetweenISOInclusiveEnd(startISO: string, endInclusiveISO: string): number {
  const ms =
    parseISODateUTC(addDaysISO(endInclusiveISO, 1)).getTime() -
    parseISODateUTC(startISO).getTime();
  return Math.max(0, Math.round(ms / 86400000));
}

/**
 * Normalizes flexible date strings (DD/MM/YYYY, YYYY-MM-DD, etc.) into YYYY-MM-DD when possible.
 */
function resolveEffectiveISO(effectiveDateISO?: string, raw?: string): string | undefined {
  if (effectiveDateISO && /^\d{4}-\d{2}-\d{2}$/.test(effectiveDateISO.trim())) {
    return effectiveDateISO.trim();
  }
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
  const slash = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(trimmed);
  if (slash) {
    const d = Math.trunc(Number(slash[1]));
    const m = Math.trunc(Number(slash[2]));
    const y = Math.trunc(Number(slash[3]));
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }
  return undefined;
}

/**
 * Deterministic application-side IFRS 9 / period-based loan roll-forward engine.
 * Computes exact day-count interest from disbursement date to reporting date across
 * all Previous and Projected years, guarantees unbroken roll-forward continuity,
 * avoids double-counting principal/interest, and settles the final projected year to NIL (0).
 */
export function computeDeterministicLoanAdjustmentYears(
  input: DeterministicLoanAdjustmentInput
): DeterministicLoanAdjustmentPlan {
  const {
    financialYearEnd,
    applicableInterestRatePct,
    investmentAmount,
    openingOutstandingPrincipal,
    originalLoanAmount,
    disbursementDateRaw,
    effectiveDateISO: rawEffISO,
    annualSummaries,
    modelYears,
  } = input;

  const sortedYears = [...modelYears].sort((a, b) => a.year - b.year);
  const schedByYear = new Map(annualSummaries.map(s => [s.financialYear, s]));
  const schedYears = annualSummaries.map(s => s.financialYear).sort((a, b) => a - b);
  const firstSchedYear = schedYears[0];
  const lastSchedYear = schedYears[schedYears.length - 1];
  const firstRepayYear =
    annualSummaries
      .filter(s => s.installmentCount > 0)
      .map(s => s.financialYear)
      .sort((a, b) => a - b)[0] ?? firstSchedYear;

  const resolvedEffISO = resolveEffectiveISO(rawEffISO, disbursementDateRaw);
  const effYearMatch = resolvedEffISO
    ? sortedYears.find(y => resolvedEffISO >= y.fyStartDateISO && resolvedEffISO <= y.fyEndDateISO)?.year
    : undefined;
  const effectiveFY = effYearMatch ?? firstSchedYear ?? sortedYears[0]?.year;

  const histYears = sortedYears.filter(y => !y.isProjected).map(y => y.year);
  const maxHistYear = histYears[histYears.length - 1];
  const projYears = sortedYears.filter(y => y.isProjected).map(y => y.year);
  const finalProjYear = projYears[projYears.length - 1];

  const hasExistingHistDebt = sortedYears.some(
    y => !y.isProjected && y.existingLongTermBorrowings > 0.01
  );
  const isFutureRescheduling = Boolean(
    maxHistYear !== undefined &&
      effectiveFY !== undefined &&
      effectiveFY > maxHistYear &&
      (investmentAmount > 0 || openingOutstandingPrincipal > 0)
  );
  const isFreshDisbursementInHist = Boolean(
    effectiveFY !== undefined &&
      maxHistYear !== undefined &&
      effectiveFY <= maxHistYear &&
      originalLoanAmount <= 0.01 &&
      !isFutureRescheduling
  );

  // Determine pre-rescheduling anchor principal vs capitalized/amortized total
  const preReschedAnchor =
    openingOutstandingPrincipal > 0 && openingOutstandingPrincipal < investmentAmount * 0.9999
      ? r2(openingOutstandingPrincipal)
      : r2(investmentAmount);
  const rateFrac = Math.max(0, applicableInterestRatePct) / 100;

  const yearsOut: AILoanAdjustmentYearPlan[] = [];
  let runningOpening = 0;
  let capitalizedCumulative = 0;
  let freshDisbursedDone = false;

  for (let i = 0; i < sortedYears.length; i++) {
    const my = sortedYears[i];
    const sched = schedByYear.get(my.year);
    const fyTotalDays = Math.max(360, my.fyTotalDays);
    const isFinalProj = finalProjYear !== undefined && my.year === finalProjYear;

    const opening = i === 0 ? 0 : runningOpening;
    let periodStartISO = my.fyStartDateISO;
    const periodEndISO = my.fyEndDateISO;
    let activeDays = 0;
    let disbAdj = 0;
    let periodInt = 0;
    let capAdj = 0;
    let prinRepay = 0;
    let finCostAdj = 0;
    let closing = 0;
    let reasoning = '';

    if (isFreshDisbursementInHist && effectiveFY !== undefined && my.year < effectiveFY && !hasExistingHistDebt) {
      // Pre-disbursement historical period prior to fresh disbursement date
      activeDays = 0;
      closing = 0;
      reasoning = `Pre-disbursement period prior to ${resolvedEffISO || disbursementDateRaw || `FY ${effectiveFY}`}.`;
    } else if (isFutureRescheduling && !my.isProjected && effectiveFY !== undefined && my.year < effectiveFY) {
      // Pre-rescheduling historical years: maintain existing/rescheduled facility continuity smoothly
      const stepRepay =
        my.existingRepaymentOfBorrowings > 0 && my.existingLongTermBorrowings > 0
          ? r2(my.existingRepaymentOfBorrowings)
          : 0;
      const histOpen =
        i === 0
          ? r2(
              my.existingLongTermBorrowings > 0
                ? my.existingLongTermBorrowings + stepRepay
                : preReschedAnchor
            )
          : opening;
      const adjustedOpening = i === 0 ? histOpen : opening;
      activeDays = fyTotalDays;
      const clampedStepRepay = Math.min(adjustedOpening, stepRepay);
      if (my.existingLongTermBorrowings > 0.01) {
        const targetClose = r2(my.existingLongTermBorrowings);
        if (clampedStepRepay === 0 && targetClose > adjustedOpening + 0.01) {
          closing = targetClose;
          disbAdj = r2(targetClose - adjustedOpening);
          prinRepay = 0;
        } else {
          prinRepay = clampedStepRepay;
          closing = Math.max(0, r2(adjustedOpening - prinRepay));
        }
      } else if (my.year === maxHistYear) {
        // Last historical year arrives at preReschedAnchor if no historical balance was supplied
        closing = preReschedAnchor;
        disbAdj = closing > adjustedOpening ? r2(closing - adjustedOpening) : 0;
        prinRepay = adjustedOpening > closing ? r2(adjustedOpening - closing) : 0;
      } else {
        prinRepay = clampedStepRepay;
        closing = Math.max(0, r2(adjustedOpening - prinRepay));
      }
      const avgBal = r2((adjustedOpening + closing) / 2);
      periodInt = r2(avgBal * rateFrac * (activeDays / fyTotalDays));
      finCostAdj = periodInt > 0 ? periodInt : r2(my.existingFinanceCost);
      // Rewrite opening on first year when historical balance already existed before window start
      if (i === 0) {
        yearsOut.push({
          year: my.year,
          isProjected: my.isProjected,
          periodStartISO,
          periodEndISO,
          activeDays,
          fyTotalDays,
          applicableInterestRatePct: r2(applicableInterestRatePct),
          openingLongTermLoan: adjustedOpening,
          disbursementAdjustment: disbAdj,
          periodInterestAccrued: periodInt,
          capitalizedInterestAdjustment: capAdj,
          scheduledPrincipalRepayment: prinRepay,
          closingLongTermLoan: closing,
          financeCostAdjustment: finCostAdj,
          reasoning: `Pre-rescheduling balance @ ${applicableInterestRatePct}% p.a. (${activeDays}/${fyTotalDays} days).`,
        });
        runningOpening = closing;
        continue;
      }
      reasoning = `Pre-rescheduling continuity @ ${applicableInterestRatePct}% p.a. (${activeDays}/${fyTotalDays} days).`;
    } else if (sched && (!effectiveFY || my.year >= effectiveFY)) {
      // Active schedule-covered year
      const isEffYr = effectiveFY !== undefined && my.year === effectiveFY;
      if (isEffYr && resolvedEffISO && resolvedEffISO > my.fyStartDateISO && resolvedEffISO <= my.fyEndDateISO) {
        periodStartISO = resolvedEffISO;
        activeDays = daysBetweenISOInclusiveEnd(resolvedEffISO, my.fyEndDateISO);
      } else {
        activeDays = fyTotalDays;
      }

      if (
        isFreshDisbursementInHist &&
        isEffYr &&
        opening <= 0.01 &&
        !freshDisbursedDone
      ) {
        disbAdj = preReschedAnchor;
        freshDisbursedDone = true;
      } else if (sched.disbursementAmount > 0 && opening <= 0.01 && !freshDisbursedDone) {
        disbAdj = r2(sched.disbursementAmount);
        freshDisbursedDone = true;
      }

      prinRepay = r2(sched.totalPrincipal);

      if (sched.installmentCount === 0) {
        // Disbursement / moratorium year inside schedule with zero installment repayments yet
        const interestBase = disbAdj > 0 ? disbAdj : opening;
        periodInt = r2(interestBase * rateFrac * (activeDays / fyTotalDays));
        const capBudget = Math.max(0, r2(investmentAmount - preReschedAnchor - capitalizedCumulative));
        if (capBudget > 0) {
          const nextIsFirstRepay = firstRepayYear !== undefined && my.year + 1 >= firstRepayYear;
          capAdj = nextIsFirstRepay ? capBudget : Math.min(capBudget, periodInt);
          capitalizedCumulative = r2(capitalizedCumulative + capAdj);
        }
        finCostAdj = periodInt > 0 ? periodInt : r2(sched.totalProfit);
        reasoning = `${activeDays}/${fyTotalDays}d accrued @ ${applicableInterestRatePct}% p.a. from ${periodStartISO}.`;
      } else {
        // Repayment year: Finance Cost = scheduled Inst. Profit (+ pre-effective prorated interest if mid-year rescheduling)
        let preEffInt = 0;
        if (isEffYr && resolvedEffISO && resolvedEffISO > my.fyStartDateISO && opening > 0) {
          const preDays = Math.max(0, fyTotalDays - activeDays);
          preEffInt = r2(opening * rateFrac * (preDays / fyTotalDays));
          activeDays = fyTotalDays;
          periodStartISO = my.fyStartDateISO;
        }
        periodInt = r2(sched.totalProfit + preEffInt);
        finCostAdj = periodInt;
        reasoning = `Schedule principal ${prinRepay.toLocaleString()} & profit ${finCostAdj.toLocaleString()}.`;
      }

      closing = Math.max(0, r2(opening + disbAdj + capAdj - prinRepay));
    } else if (
      effectiveFY !== undefined &&
      my.year > effectiveFY &&
      lastSchedYear !== undefined &&
      my.year < lastSchedYear
    ) {
      // Holding / moratorium gap year between disbursement and first scheduled installment
      activeDays = fyTotalDays;
      periodInt = r2(opening * rateFrac * (activeDays / fyTotalDays));
      const capBudget = Math.max(0, r2(investmentAmount - preReschedAnchor - capitalizedCumulative));
      if (capBudget > 0) {
        const nextIsFirstRepay = firstRepayYear !== undefined && my.year + 1 >= firstRepayYear;
        capAdj = nextIsFirstRepay ? capBudget : Math.min(capBudget, periodInt);
        capitalizedCumulative = r2(capitalizedCumulative + capAdj);
      }
      finCostAdj = capBudget > 0 && my.year + 1 >= (firstRepayYear ?? my.year + 1) ? capAdj : periodInt;
      closing = Math.max(0, r2(opening + disbAdj + capAdj - prinRepay));
      reasoning = `Moratorium period @ ${applicableInterestRatePct}% p.a. bridging toward amortized principal.`;
    } else if (my.isProjected && lastSchedYear !== undefined && my.year > lastSchedYear) {
      // Post-maturity projected year after final schedule installment
      activeDays = fyTotalDays;
      prinRepay = opening > 0 ? opening : 0;
      closing = 0;
      finCostAdj = 0;
      reasoning = isFinalProj ? 'Final projected year strictly NIL (0).' : 'Post-settlement zero balance.';
    } else if (my.isProjected && opening > 0) {
      // Uncovered projected transition year (e.g. projected year before rescheduling starts)
      activeDays = fyTotalDays;
      periodInt = r2(opening * rateFrac * (activeDays / fyTotalDays));
      finCostAdj = periodInt;
      closing = opening;
      reasoning = `Pre-rescheduling transition @ ${applicableInterestRatePct}% p.a.`;
    } else {
      activeDays = 0;
      closing = 0;
      reasoning = isFinalProj ? 'Final projected year strictly NIL (0).' : 'Zero active loan balance.';
    }

    // Strict final projected year settlement guarantee -> closingLongTermLoan MUST equal 0 (NIL)
    if (isFinalProj && closing > 0.005) {
      prinRepay = r2(opening + disbAdj + capAdj);
      closing = 0;
      reasoning = 'Final projected year settled strictly to NIL (0).';
    }

    yearsOut.push({
      year: my.year,
      isProjected: my.isProjected,
      periodStartISO,
      periodEndISO,
      activeDays,
      fyTotalDays,
      applicableInterestRatePct: r2(applicableInterestRatePct),
      openingLongTermLoan: opening,
      disbursementAdjustment: disbAdj,
      periodInterestAccrued: periodInt,
      capitalizedInterestAdjustment: capAdj,
      scheduledPrincipalRepayment: prinRepay,
      closingLongTermLoan: closing,
      financeCostAdjustment: finCostAdj,
      reasoning,
    });

    runningOpening = closing;
  }

  const finalProjEntry =
    finalProjYear !== undefined
      ? yearsOut.find(y => y.year === finalProjYear)
      : yearsOut[yearsOut.length - 1];

  return {
    investmentAmount,
    openingOutstandingPrincipal,
    disbursementDateISO: resolvedEffISO || disbursementDateRaw || '',
    reportingYearEnd: financialYearEnd,
    applicableInterestRatePct: r2(applicableInterestRatePct),
    isFinalProjectedYearNil: finalProjEntry ? Math.abs(finalProjEntry.closingLongTermLoan) < 0.01 : true,
    methodologySummary: `Period-adjusted loan calculations @ ${r2(applicableInterestRatePct)}% p.a. from ${resolvedEffISO || disbursementDateRaw || 'schedule disbursement'} through each ${financialYearEnd} reporting period, settling strictly to NIL (0) in FY ${finalProjYear ?? ''}.`,
    years: yearsOut,
  };
}

export interface ReconcileAIResult {
  valid: boolean;
  rejectionReason?: string;
  warnings: string[];
  methodologySummary: string;
  years: AILoanAdjustmentYearPlan[];
}

/**
 * Validates AI model output strictly against the uploaded Repayment Schedule & deterministic IFRS 9 ledger.
 * Rejects incomplete backup responses (missing years or corrupted payloads) and anchors exact
 * arithmetic & final projected year NIL settlement deterministically so calculation accuracy never
 * degrades across different AI models.
 */
export function reconcileAndValidateAIPlanYears(params: {
  aiPayload: { methodologySummary?: unknown; years?: unknown };
  deterministicPlan: DeterministicLoanAdjustmentPlan;
  modelYears: DeterministicModelYearInput[];
  annualSummaries: DeterministicLoanSummaryInput[];
  applicableInterestRatePct: number;
}): ReconcileAIResult {
  const { aiPayload, deterministicPlan, modelYears, annualSummaries, applicableInterestRatePct } = params;
  const warnings: string[] = [];

  if (!aiPayload || typeof aiPayload !== 'object' || !Array.isArray(aiPayload.years)) {
    return {
      valid: false,
      rejectionReason: 'AI response did not include a valid years array.',
      warnings,
      methodologySummary: deterministicPlan.methodologySummary,
      years: [],
    };
  }

  const aiYearMap = new Map<number, Record<string, unknown>>();
  for (const item of aiPayload.years) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Record<string, unknown>;
    const yr = Math.trunc(Number(rec.year));
    if (Number.isInteger(yr) && !aiYearMap.has(yr)) {
      aiYearMap.set(yr, rec);
    }
  }

  // Reject incomplete model outputs (missing required modelYears)
  const missingYears = modelYears.filter(my => !aiYearMap.has(my.year)).map(my => my.year);
  if (missingYears.length > 0) {
    return {
      valid: false,
      rejectionReason: `AI response omitted required financial year(s): ${missingYears.join(', ')}.`,
      warnings,
      methodologySummary: deterministicPlan.methodologySummary,
      years: [],
    };
  }

  const schedByYear = new Map(annualSummaries.map(s => [s.financialYear, s]));
  const detByYear = new Map(deterministicPlan.years.map(d => [d.year, d]));
  const projYears = modelYears.filter(y => y.isProjected).map(y => y.year);
  const finalProjYear = projYears[projYears.length - 1];

  const normalizedYears: AILoanAdjustmentYearPlan[] = [];
  let runningOpening = 0;

  for (let i = 0; i < modelYears.length; i++) {
    const my = modelYears[i];
    const aiYr = aiYearMap.get(my.year)!;
    const det = detByYear.get(my.year)!;
    const sched = schedByYear.get(my.year);

    const checkFiniteNonNeg = (v: unknown): number | null => {
      const n = Number(v);
      return Number.isFinite(n) && n >= -0.01 ? Math.max(0, r2(n)) : null;
    };

    const aiOpen = checkFiniteNonNeg(aiYr.openingLongTermLoan);
    const aiDisb = checkFiniteNonNeg(aiYr.disbursementAdjustment);
    const aiCap = checkFiniteNonNeg(aiYr.capitalizedInterestAdjustment);
    const aiRepay = checkFiniteNonNeg(aiYr.scheduledPrincipalRepayment);
    const aiClosing = checkFiniteNonNeg(aiYr.closingLongTermLoan);
    const aiFinCost = checkFiniteNonNeg(aiYr.financeCostAdjustment);
    const aiPeriodInt = checkFiniteNonNeg(aiYr.periodInterestAccrued);

    if (
      aiOpen === null ||
      aiDisb === null ||
      aiCap === null ||
      aiRepay === null ||
      aiClosing === null ||
      aiFinCost === null
    ) {
      return {
        valid: false,
        rejectionReason: `AI response contained invalid or negative numeric fields for FY ${my.year}.`,
        warnings,
        methodologySummary: deterministicPlan.methodologySummary,
        years: [],
      };
    }

    // Detect gross hallucination vs deterministic schedule math on active schedule repayment years
    if (sched && sched.totalPrincipal > 0 && Math.abs(aiRepay - sched.totalPrincipal) > Math.max(5, sched.totalPrincipal * 0.25)) {
      warnings.push(
        `FY ${my.year} AI principal (${aiRepay}) differed from uploaded schedule (${sched.totalPrincipal}); locked to deterministic schedule figure.`
      );
    }

    // Anchor exact arithmetic deterministically while accepting AI reasoning & verified close matches
    const opening = i === 0 ? det.openingLongTermLoan : runningOpening;
    const withinDetTolerance =
      Math.abs(aiOpen - opening) <= 2 &&
      Math.abs(aiDisb - det.disbursementAdjustment) <= 2 &&
      Math.abs(aiCap - det.capitalizedInterestAdjustment) <= 2 &&
      Math.abs(aiRepay - det.scheduledPrincipalRepayment) <= 2 &&
      Math.abs(aiFinCost - det.financeCostAdjustment) <= Math.max(5, det.financeCostAdjustment * 0.02);

    const disbAdj = det.disbursementAdjustment;
    const capAdj = det.capitalizedInterestAdjustment;
    let prinRepay = det.scheduledPrincipalRepayment;
    const periodInt = withinDetTolerance && aiPeriodInt !== null ? aiPeriodInt : det.periodInterestAccrued;
    const finCostAdj = det.financeCostAdjustment;
    let closing = Math.max(0, r2(opening + disbAdj + capAdj - prinRepay));

    if (finalProjYear !== undefined && my.year === finalProjYear && closing > 0) {
      prinRepay = r2(opening + disbAdj + capAdj);
      closing = 0;
    }

    const aiReason = typeof aiYr.reasoning === 'string' ? aiYr.reasoning.trim().slice(0, 400) : '';
    const aiStart = typeof aiYr.periodStartISO === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(aiYr.periodStartISO.trim())
      ? aiYr.periodStartISO.trim()
      : det.periodStartISO;
    const aiEnd = typeof aiYr.periodEndISO === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(aiYr.periodEndISO.trim())
      ? aiYr.periodEndISO.trim()
      : det.periodEndISO;

    normalizedYears.push({
      year: my.year,
      isProjected: my.isProjected,
      periodStartISO: aiStart === det.periodStartISO ? aiStart : det.periodStartISO,
      periodEndISO: aiEnd === det.periodEndISO ? aiEnd : det.periodEndISO,
      activeDays: det.activeDays,
      fyTotalDays: det.fyTotalDays,
      applicableInterestRatePct: r2(applicableInterestRatePct),
      openingLongTermLoan: opening,
      disbursementAdjustment: disbAdj,
      periodInterestAccrued: periodInt,
      capitalizedInterestAdjustment: capAdj,
      scheduledPrincipalRepayment: prinRepay,
      closingLongTermLoan: closing,
      financeCostAdjustment: finCostAdj,
      reasoning: aiReason || det.reasoning,
    });

    runningOpening = closing;
  }

  const aiSummary =
    typeof aiPayload.methodologySummary === 'string' && aiPayload.methodologySummary.trim().length > 10
      ? aiPayload.methodologySummary.trim().slice(0, 1000)
      : deterministicPlan.methodologySummary;

  return {
    valid: true,
    warnings,
    methodologySummary: aiSummary,
    years: normalizedYears,
  };
}
