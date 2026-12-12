import React, { useState, useEffect } from 'react';
import {
  Landmark,
  CheckCircle2,
  AlertTriangle,
  Sparkles,
  ChevronDown,
  ChevronUp,
  RotateCcw,
  Lock,
  ShieldCheck,
  RefreshCw,
  X,
} from 'lucide-react';
import {
  CompanyProfile,
  ProjectedLongTermLoanPlan,
} from '../types/financial';

interface ProjectedLoanSettlementCardProps {
  plan: ProjectedLongTermLoanPlan;
  companyProfile: CompanyProfile;
  aiPlanPreview?: ProjectedLongTermLoanPlan | null;
  isRecommendingAI?: boolean;
  aiError?: string | null;
  hasUndoSnapshot?: boolean;
  onApplyGradualAmortization: () => void;
  onRecommendWithAI: () => void;
  onApplyAIRecommendation?: () => void;
  onDismissAIPreview?: () => void;
  onUndo?: () => void;
  compactByDefault?: boolean;
}

function fmtAmt(val: number): string {
  if (!Number.isFinite(val)) return '0';
  if (Math.abs(val) < 0.005) return '0';
  const abs = Math.abs(val);
  const hasCents = Math.abs(abs - Math.round(abs)) >= 0.005;
  const s = hasCents
    ? abs.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
    : Math.round(abs).toLocaleString('en-US');
  return val < 0 ? `-${s}` : s;
}

export const ProjectedLoanSettlementCard: React.FC<ProjectedLoanSettlementCardProps> = ({
  plan,
  companyProfile,
  aiPlanPreview = null,
  isRecommendingAI = false,
  aiError = null,
  hasUndoSnapshot = false,
  onApplyGradualAmortization,
  onRecommendWithAI,
  onApplyAIRecommendation,
  onDismissAIPreview,
  onUndo,
  compactByDefault = false,
}) => {
  const { capacityAssessment } = plan;
  const hasIssue = !capacityAssessment.isFinalYearNil || !capacityAssessment.isGraduallyDecreasing || capacityAssessment.hasCapacityShortfall;
  const [expanded, setExpanded] = useState<boolean>(!compactByDefault || hasIssue);

  useEffect(() => {
    if (aiPlanPreview || aiError || !capacityAssessment.isFinalYearNil || capacityAssessment.hasCapacityShortfall) {
      setExpanded(true);
    }
  }, [aiPlanPreview, aiError, capacityAssessment.isFinalYearNil, capacityAssessment.hasCapacityShortfall]);

  if (plan.years.length === 0) return null;

  const activePlan = aiPlanPreview ?? plan;
  const activeAssess = activePlan.capacityAssessment;
  const currencyPrefix = companyProfile.reportingCurrency ? `${companyProfile.reportingCurrency} ` : '';

  const statusBadge = !capacityAssessment.isFinalYearNil
    ? {
        label: `FY ${capacityAssessment.finalProjectedYear} LT = ${fmtAmt(capacityAssessment.finalClosingLongTermLoan)} (Must Be 0.00)`,
        cls: 'bg-rose-50 border-rose-300 text-rose-800',
      }
    : capacityAssessment.hasCapacityShortfall
    ? {
        label: `FY ${capacityAssessment.finalProjectedYear} = 0.00 · Capacity Shortfall Alert`,
        cls: 'bg-amber-50 border-amber-300 text-amber-900',
      }
    : {
        label: `FY ${capacityAssessment.finalProjectedYear} Settled = 0.00 (NIL)`,
        cls: 'bg-emerald-50 border-emerald-300 text-emerald-800',
      };

  return (
    <div className="bg-white/94 backdrop-blur-md border border-slate-200/90 rounded-2xl shadow-sm overflow-hidden">
      {/* Header Bar */}
      <div className="p-4 sm:p-5 flex flex-col lg:flex-row lg:items-center justify-between gap-3 bg-gradient-to-r from-slate-50/90 via-white to-emerald-50/40 border-b border-slate-200/80">
        <div className="flex items-start gap-3">
          <div className="w-9 h-9 rounded-xl bg-emerald-50 border border-emerald-200 flex items-center justify-center text-emerald-700 shrink-0">
            <Landmark className="w-4 h-4" />
          </div>
          <div className="space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-sm font-bold text-slate-900">
                Projected Long-Term Loan Gradual Repayment &amp; Terminal Settlement
              </h3>
              <span className={`text-[11px] font-semibold px-2 py-0.5 rounded-md border ${statusBadge.cls}`}>
                {statusBadge.label}
              </span>
            </div>
            <p className="text-xs text-slate-600 leading-relaxed">
              {activePlan.methodologySummary}
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {hasUndoSnapshot && onUndo && (
            <button
              type="button"
              onClick={onUndo}
              className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-lg transition-colors flex items-center gap-1"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Undo
            </button>
          )}
          <button
            type="button"
            onClick={onRecommendWithAI}
            disabled={isRecommendingAI}
            className="px-3 py-1.5 text-xs font-semibold text-sky-800 bg-sky-50 hover:bg-sky-100 disabled:opacity-60 border border-sky-300 rounded-lg transition-colors flex items-center gap-1.5"
          >
            {isRecommendingAI ? (
              <RefreshCw className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Sparkles className="w-3.5 h-3.5" />
            )}
            {isRecommendingAI ? 'Analyzing Cash Capacity...' : 'Recommend Schedule with AI'}
          </button>
          <button
            type="button"
            onClick={onApplyGradualAmortization}
            className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-colors flex items-center gap-1.5 border ${
              !capacityAssessment.isFinalYearNil || !capacityAssessment.isGraduallyDecreasing
                ? 'bg-emerald-600 hover:bg-emerald-700 text-white border-emerald-600 shadow-xs'
                : 'bg-white hover:bg-slate-50 text-emerald-800 border-emerald-300'
            }`}
          >
            <CheckCircle2 className="w-3.5 h-3.5" />
            Apply Gradual Amortization (Final = 0.00)
          </button>
          <button
            type="button"
            onClick={() => setExpanded(prev => !prev)}
            className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg border border-slate-200 transition-colors"
            aria-label={expanded ? 'Collapse Loan Settlement Details' : 'Expand Loan Settlement Details'}
          >
            {expanded ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
          </button>
        </div>
      </div>

      {/* Compact Metrics Strip */}
      <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 px-4 sm:px-5 py-3 bg-slate-50/70 border-b border-slate-200/70 text-xs">
        <div className="bg-white border border-slate-200 rounded-xl px-3 py-2">
          <div className="text-[11px] text-slate-500">Opening Long-Term Loan</div>
          <div className="font-mono font-bold text-slate-900 tabular-nums mt-0.5">
            {currencyPrefix}{fmtAmt(activeAssess.openingLongTermLoan)}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl px-3 py-2">
          <div className="text-[11px] text-slate-500">
            Final Year (FY {activeAssess.finalProjectedYear}) Closing LT
          </div>
          <div
            className={`font-mono font-bold tabular-nums mt-0.5 ${
              activeAssess.isFinalYearNil ? 'text-emerald-700' : 'text-rose-700'
            }`}
          >
            {currencyPrefix}{fmtAmt(activeAssess.finalClosingLongTermLoan)}
            {activeAssess.isFinalYearNil ? ' (NIL)' : ''}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl px-3 py-2">
          <div className="text-[11px] text-slate-500">Min EBITDA / Cash DSCR</div>
          <div
            className={`font-mono font-bold tabular-nums mt-0.5 ${
              activeAssess.minEbitdaDscr < 1.0 || activeAssess.minCashDscr < 1.0
                ? 'text-rose-700'
                : activeAssess.minEbitdaDscr < 1.25
                ? 'text-amber-700'
                : 'text-emerald-700'
            }`}
          >
            {activeAssess.minEbitdaDscr >= 99 ? 'N/A' : `${activeAssess.minEbitdaDscr.toFixed(2)}x`}
            {' / '}
            {activeAssess.minCashDscr >= 99 ? 'N/A' : `${activeAssess.minCashDscr.toFixed(2)}x`}
          </div>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl px-3 py-2">
          <div className="text-[11px] text-slate-500">Net Cash Capacity Surplus / (Shortfall)</div>
          <div
            className={`font-mono font-bold tabular-nums mt-0.5 ${
              activeAssess.hasCapacityShortfall ? 'text-amber-800' : 'text-emerald-700'
            }`}
          >
            {activeAssess.capacitySurplusOrShortfall >= 0 ? '+' : ''}
            {currencyPrefix}{fmtAmt(activeAssess.capacitySurplusOrShortfall)}
          </div>
        </div>
      </div>

      {expanded && (
        <div className="p-4 sm:p-5 space-y-4">
          {/* AI Error Banner */}
          {aiError && (
            <div className="bg-rose-50 border border-rose-300 text-rose-900 rounded-xl p-3 text-xs flex items-start justify-between gap-3">
              <div className="flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-rose-700 shrink-0 mt-0.5" />
                <span>{aiError}</span>
              </div>
              {onDismissAIPreview && (
                <button
                  type="button"
                  onClick={onDismissAIPreview}
                  className="text-rose-700 hover:text-rose-950 p-0.5"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          )}

          {/* AI Schedule Preview Banner */}
          {aiPlanPreview && (
            <div className="bg-sky-50/90 border border-sky-300 rounded-xl p-4 space-y-2.5 text-xs">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-bold text-sky-950">
                  <Sparkles className="w-4 h-4 text-sky-700" />
                  <span>
                    AI-Recommended Gradual Repayment Preview
                    {aiPlanPreview.modelUsed ? ` (${aiPlanPreview.modelUsed})` : ''}
                  </span>
                </div>
                <div className="flex items-center gap-2">
                  {onApplyAIRecommendation && (
                    <button
                      type="button"
                      onClick={onApplyAIRecommendation}
                      className="px-3 py-1 bg-sky-700 hover:bg-sky-800 text-white font-semibold rounded-lg transition-colors"
                    >
                      Apply AI Schedule to Statements
                    </button>
                  )}
                  {onDismissAIPreview && (
                    <button
                      type="button"
                      onClick={onDismissAIPreview}
                      className="px-2.5 py-1 bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 rounded-lg font-medium"
                    >
                      Dismiss
                    </button>
                  )}
                </div>
              </div>
              <p className="text-sky-900 leading-relaxed">{aiPlanPreview.methodologySummary}</p>
            </div>
          )}

          {/* Warnings & Actionable User Guidance (No Artificial Cash Flows) */}
          {activeAssess.warnings.length > 0 && (
            <div
              className={`rounded-xl p-4 text-xs space-y-2 border ${
                !activeAssess.isFinalYearNil
                  ? 'bg-rose-50/80 border-rose-300 text-rose-950'
                  : 'bg-amber-50/90 border-amber-300 text-amber-950'
              }`}
            >
              <div className="flex items-center gap-2 font-bold">
                <AlertTriangle className="w-4 h-4 shrink-0" />
                <span>
                  {activeAssess.hasCapacityShortfall
                    ? `Cash-Flow Repayment Capacity Alert (Recommended Min Horizon: ${activeAssess.recommendedMinHorizonYears}Y)`
                    : 'Long-Term Loan Settlement Advisory'}
                </span>
              </div>
              <ul className="list-disc pl-5 space-y-1">
                {activeAssess.warnings.map((w, i) => (
                  <li key={i}>{w}</li>
                ))}
              </ul>
              {activeAssess.userActionGuidance.length > 0 && (
                <div className="pt-1 border-t border-amber-200/80">
                  <div className="font-semibold mb-1">Recommended Corrective Actions:</div>
                  <ul className="list-disc pl-5 space-y-1">
                    {activeAssess.userActionGuidance.map((g, i) => (
                      <li key={i}>{g}</li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          )}

          {/* Year-by-Year Gradual Loan Amortization & Cash-Flow Capacity Schedule */}
          <div className="overflow-x-auto border border-slate-200 rounded-xl">
            <table className="w-full text-xs text-left border-collapse">
              <thead>
                <tr className="bg-slate-100/90 text-slate-700 border-b border-slate-200 text-[11px] font-semibold">
                  <th className="py-2 px-3">FY</th>
                  <th className="py-2 px-3 text-right">Opening LT</th>
                  <th className="py-2 px-3 text-right">Auth. Add'l</th>
                  <th className="py-2 px-3 text-right">Principal Repaid</th>
                  <th className="py-2 px-3 text-right">Closing LT Loan</th>
                  <th className="py-2 px-3 text-right">Finance Cost</th>
                  <th className="py-2 px-3 text-right">Pre-Fin. OCF</th>
                  <th className="py-2 px-3 text-right">CapEx &amp; Div.</th>
                  <th className="py-2 px-3 text-right">Proj. Cash</th>
                  <th className="py-2 px-3 text-right">DSCR</th>
                  <th className="py-2 px-3">Capacity / Lock</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/80">
                {activePlan.years.map((row, idx) => {
                  const isFinalRow = idx === activePlan.years.length - 1;
                  const statusColor =
                    row.capacityStatus === 'DEFICIT'
                      ? 'bg-rose-50 text-rose-800 border-rose-300'
                      : row.capacityStatus === 'TIGHT'
                      ? 'bg-amber-50 text-amber-800 border-amber-300'
                      : row.capacityStatus === 'ADEQUATE'
                      ? 'bg-sky-50 text-sky-800 border-sky-300'
                      : 'bg-emerald-50 text-emerald-800 border-emerald-300';
                  return (
                    <tr
                      key={row.year}
                      className={isFinalRow ? 'bg-emerald-50/40 font-medium' : 'bg-white hover:bg-slate-50/60'}
                    >
                      <td className="py-2 px-3 font-mono font-bold text-slate-900">
                        {row.year}
                        {isFinalRow && (
                          <span className="ml-1.5 text-[10px] font-sans font-semibold text-emerald-700">
                            (Final)
                          </span>
                        )}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700">
                        {fmtAmt(row.openingLongTermLoan)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-600">
                        {fmtAmt(row.authorizedAdditionalBorrowings)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums font-semibold text-rose-700">
                        ({fmtAmt(row.scheduledOrPlannedLtRepayment)})
                      </td>
                      <td
                        className={`py-2 px-3 text-right font-mono tabular-nums font-bold ${
                          isFinalRow && Math.abs(row.closingLongTermLoan) < 0.05
                            ? 'text-emerald-700'
                            : isFinalRow
                            ? 'text-rose-700'
                            : 'text-slate-900'
                        }`}
                      >
                        {fmtAmt(row.closingLongTermLoan)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700">
                        {fmtAmt(row.estimatedFinanceCost)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700">
                        {fmtAmt(row.preFinancingOperatingCashFlow)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-600">
                        {fmtAmt(row.projectedCapex + row.projectedDividends)}
                      </td>
                      <td
                        className={`py-2 px-3 text-right font-mono tabular-nums font-semibold ${
                          row.projectedClosingCash < -0.05 ? 'text-rose-700' : 'text-slate-800'
                        }`}
                      >
                        {fmtAmt(row.projectedClosingCash)}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-slate-700">
                        {row.ebitdaDscr >= 99 ? 'N/A' : `${row.ebitdaDscr.toFixed(2)}x`}
                      </td>
                      <td className="py-2 px-3">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className={`text-[10px] font-semibold px-1.5 py-0.5 rounded border ${statusColor}`}>
                            {row.capacityStatus}
                          </span>
                          {row.isScheduleLocked && (
                            <span
                              className="inline-flex items-center gap-0.5 text-[10px] text-amber-800 bg-amber-50 border border-amber-200 px-1.5 py-0.5 rounded"
                              title="Locked by uploaded Repayment Schedule"
                            >
                              <Lock className="w-2.5 h-2.5" />
                              Sched
                            </span>
                          )}
                          {!row.isScheduleLocked && row.isUserProtected && (
                            <span
                              className="inline-flex items-center gap-0.5 text-[10px] text-sky-800 bg-sky-50 border border-sky-200 px-1.5 py-0.5 rounded"
                              title="Protected user-entered value"
                            >
                              <ShieldCheck className="w-2.5 h-2.5" />
                              Protected
                            </span>
                          )}
                        </div>
                        {row.rationale && (
                          <div className="text-[10px] text-slate-500 mt-0.5 leading-snug">{row.rationale}</div>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
