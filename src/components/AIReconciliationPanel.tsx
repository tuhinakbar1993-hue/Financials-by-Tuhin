import React, { useState, useMemo } from 'react';
import {
  ShieldCheck,
  ShieldAlert,
  Sparkles,
  CheckCircle2,
  AlertTriangle,
  Lock,
  Unlock,
  RotateCcw,
  Check,
  X,
  Edit3,
  ChevronDown,
  ChevronUp,
  RefreshCw,
  GitBranch,
  AlertCircle,
} from 'lucide-react';
import {
  AIReconciliationAdjustmentProposal,
  AIReconciliationSessionResult,
  CompanyProfile,
  DetectedModelDiscrepancy,
  ProtectedUserInputEntry,
  ReconciliationChangeEvent,
} from '../types/financial';

interface AIReconciliationPanelProps {
  companyProfile: CompanyProfile;
  discrepancies: DetectedModelDiscrepancy[];
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
  recentChanges: ReconciliationChangeEvent[];
  autoCascadeEnabled: boolean;
  onToggleAutoCascade: (enabled: boolean) => void;
  onToggleProtectedKey: (key: string, isProtected: boolean) => void;
  aiResult: AIReconciliationSessionResult | null;
  isAnalyzing: boolean;
  aiError: string | null;
  onRunAIReconciliation: () => void;
  onApproveProposal: (proposalId: string) => void;
  onModifyAndApproveProposal: (proposalId: string, modifiedValue: number) => void;
  onRejectProposal: (proposalId: string) => void;
  onApproveAllSafeProposals: () => void;
  onDismissAIResult: () => void;
  hasUndoSnapshot: boolean;
  onUndoLastReconciliation: () => void;
  compactHeaderOnly?: boolean;
}

function fmtNum(val: number): string {
  if (!Number.isFinite(val)) return '0';
  if (Math.abs(val) < 0.005) return '0';
  const abs = Math.abs(val);
  const hasCents = Math.abs(abs - Math.round(abs)) >= 0.005;
  const formatted = hasCents
    ? abs.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
    : Math.round(abs).toLocaleString('en-US');
  return val < 0 ? `-${formatted}` : formatted;
}

export const AIReconciliationPanel: React.FC<AIReconciliationPanelProps> = ({
  companyProfile,
  discrepancies,
  protectedUserInputs,
  recentChanges,
  autoCascadeEnabled,
  onToggleAutoCascade,
  onToggleProtectedKey,
  aiResult,
  isAnalyzing,
  aiError,
  onRunAIReconciliation,
  onApproveProposal,
  onModifyAndApproveProposal,
  onRejectProposal,
  onApproveAllSafeProposals,
  onDismissAIResult,
  hasUndoSnapshot,
  onUndoLastReconciliation,
  compactHeaderOnly = false,
}) => {
  const [isExpanded, setIsExpanded] = useState<boolean>(
    discrepancies.length > 0 || Boolean(aiResult && aiResult.proposals.some(p => p.status === 'pending'))
  );
  const [showProtectedDrawer, setShowProtectedDrawer] = useState<boolean>(false);
  const [editingProposalId, setEditingProposalId] = useState<string | null>(null);
  const [editDraftValue, setEditDraftValue] = useState<string>('');

  const protectedEntries = useMemo(
    () =>
      Object.values(protectedUserInputs)
        .slice()
        .sort((a, b) => (b.enteredAt || '').localeCompare(a.enteredAt || '')),
    [protectedUserInputs]
  );
  const activeProtectedCount = useMemo(
    () => protectedEntries.filter(e => e.isProtected).length,
    [protectedEntries]
  );

  const pendingProposals = useMemo(
    () => (aiResult?.proposals || []).filter(p => p.status === 'pending'),
    [aiResult]
  );
  const safePendingCount = useMemo(
    () => pendingProposals.filter(p => !p.modifiesProtectedUserInput).length,
    [pendingProposals]
  );

  const shouldRenderDetails =
    !compactHeaderOnly &&
    (isExpanded || isAnalyzing || Boolean(aiError) || pendingProposals.length > 0);

  const handleStartEdit = (prop: AIReconciliationAdjustmentProposal) => {
    setEditingProposalId(prop.id);
    setEditDraftValue(String(prop.userModifiedValue ?? prop.proposedValue));
  };

  const handleConfirmEdit = (propId: string) => {
    const parsed = Number(editDraftValue);
    if (!Number.isFinite(parsed)) return;
    onModifyAndApproveProposal(propId, parsed);
    setEditingProposalId(null);
    setEditDraftValue('');
  };

  const isClean = discrepancies.length === 0;

  return (
    <div
      className={`rounded-2xl border backdrop-blur-md shadow-sm transition-all ${
        isClean
          ? 'bg-white/92 border-emerald-200/90'
          : 'bg-amber-50/92 border-amber-300'
      }`}
    >
      {/* Top Interactive Summary Strip */}
      <div className="p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex items-start gap-3">
          <div
            className={`w-9 h-9 rounded-xl border flex items-center justify-center shrink-0 ${
              isClean
                ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                : 'bg-amber-100 border-amber-300 text-amber-800'
            }`}
          >
            {isClean ? <ShieldCheck className="w-5 h-5" /> : <ShieldAlert className="w-5 h-5" />}
          </div>
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-sm font-bold text-slate-900">
                AI Automatic Financial Statement Reconciliation
              </h3>
              {isClean ? (
                <span className="text-[11px] font-semibold text-emerald-800 bg-emerald-100/80 border border-emerald-300 px-2 py-0.5 rounded-md inline-flex items-center gap-1">
                  <CheckCircle2 className="w-3 h-3" />
                  All Statements Reconciled
                </span>
              ) : (
                <span className="text-[11px] font-bold text-amber-950 bg-amber-200/80 border border-amber-400 px-2 py-0.5 rounded-md inline-flex items-center gap-1">
                  <AlertTriangle className="w-3 h-3" />
                  {discrepancies.length} Discrepancy(ies) Detected
                </span>
              )}
              {activeProtectedCount > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setShowProtectedDrawer(prev => !prev);
                    setIsExpanded(true);
                  }}
                  className="text-[11px] font-semibold text-sky-900 bg-sky-50 hover:bg-sky-100 border border-sky-300 px-2 py-0.5 rounded-md inline-flex items-center gap-1 transition-colors"
                  title="Inspect or unlock protected user-entered inputs"
                >
                  <Lock className="w-3 h-3 text-sky-700" />
                  <span>{activeProtectedCount} Protected User Input(s)</span>
                </button>
              )}
            </div>
            <p className="text-xs text-slate-600 mt-0.5">
              {isClean
                ? `Interconnected Balance Sheet, Cash Flow, P&L, Equity & Fixed Assets checks are in agreement (${companyProfile.reportingCurrency} in ${companyProfile.reportingUnit}). User-entered values remain protected.`
                : `Detected imbalances across interconnected statements. Review traced root causes or run AI Reconciliation to propose realistic non-protected adjustments for your approval.`}
            </p>
            {recentChanges.length > 0 && recentChanges[0].autoCascadedSummary.length > 0 && (
              <div className="text-[11px] text-emerald-800 mt-1 flex items-center gap-1.5">
                <GitBranch className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                <span>
                  Latest auto-cascade ({recentChanges[0].label}
                  {recentChanges[0].year ? ` · FY ${recentChanges[0].year}` : ''}):{' '}
                  {recentChanges[0].autoCascadedSummary.slice(0, 2).join(' · ')}
                  {recentChanges[0].autoCascadedSummary.length > 2
                    ? ` (+${recentChanges[0].autoCascadedSummary.length - 2} more)`
                    : ''}
                </span>
              </div>
            )}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={() => onToggleAutoCascade(!autoCascadeEnabled)}
            className={`px-2.5 py-1.5 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 transition-colors whitespace-nowrap ${
              autoCascadeEnabled
                ? 'bg-emerald-50 border-emerald-300 text-emerald-800 hover:bg-emerald-100'
                : 'bg-white border-slate-300 text-slate-600 hover:bg-slate-50'
            }`}
            title="Automatically cascade changeable interconnected items when you edit or omit a value"
          >
            <GitBranch className="w-3.5 h-3.5" />
            <span>Auto-Cascade: {autoCascadeEnabled ? 'ON' : 'OFF'}</span>
          </button>

          <button
            type="button"
            disabled={isAnalyzing || isClean}
            onClick={() => {
              setIsExpanded(true);
              onRunAIReconciliation();
            }}
            className={`px-3.5 py-1.5 rounded-lg text-xs font-bold inline-flex items-center gap-1.5 transition-colors shadow-xs whitespace-nowrap ${
              isClean
                ? 'bg-slate-100 text-slate-400 border border-slate-200 cursor-not-allowed'
                : isAnalyzing
                ? 'bg-indigo-600 text-white opacity-85 cursor-wait'
                : 'bg-indigo-600 hover:bg-indigo-700 text-white'
            }`}
          >
            {isAnalyzing ? (
              <RefreshCw className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Sparkles className="w-3.5 h-3.5" />
            )}
            <span>{isAnalyzing ? 'Analyzing Statements...' : 'Analyze & Reconcile with AI'}</span>
          </button>

          {hasUndoSnapshot && (
            <button
              type="button"
              onClick={onUndoLastReconciliation}
              className="px-3 py-1.5 rounded-lg bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 text-xs font-semibold inline-flex items-center gap-1.5 transition-colors whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>Undo AI Change</span>
            </button>
          )}

          {!compactHeaderOnly && (
            <button
              type="button"
              onClick={() => setIsExpanded(prev => !prev)}
              className="px-2.5 py-1.5 rounded-lg bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 text-xs font-semibold inline-flex items-center gap-1 transition-colors whitespace-nowrap"
            >
              <span>{isExpanded ? 'Hide Details' : 'Details'}</span>
              {isExpanded ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
            </button>
          )}
        </div>
      </div>

      {/* Expandable Workspace: Discrepancies, AI Proposals, Unresolvable Warnings, Protected Registry */}
      {shouldRenderDetails && (
        <div className="px-4 pb-4 pt-2 border-t border-slate-200/80 space-y-4">
          {/* AI Error Alert */}
          {aiError && (
            <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-300 text-rose-900 text-xs flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="flex items-start gap-2">
                <AlertCircle className="w-4 h-4 text-rose-700 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold">AI Reconciliation Request Could Not Complete</div>
                  <div className="text-rose-800 mt-0.5">{aiError}</div>
                </div>
              </div>
              <button
                type="button"
                onClick={onRunAIReconciliation}
                className="px-3 py-1.5 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-semibold inline-flex items-center gap-1.5 shrink-0"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Retry Analysis</span>
              </button>
            </div>
          )}

          {/* Protected User Inputs Drawer */}
          {showProtectedDrawer && (
            <div className="p-3.5 rounded-xl bg-sky-50/80 border border-sky-200 space-y-2.5 text-xs">
              <div className="flex items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-bold text-sky-950">
                  <Lock className="w-4 h-4 text-sky-700" />
                  <span>Protected User-Entered Inputs Registry ({activeProtectedCount} Active)</span>
                </div>
                <button
                  type="button"
                  onClick={() => setShowProtectedDrawer(false)}
                  className="text-sky-700 hover:text-sky-950 p-1 rounded"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
              <p className="text-[11px] text-sky-900">
                User-entered values are strictly protected and are never altered automatically or by AI without your explicit permission. Unlock an entry only if you want it treated as a changeable calculation item.
              </p>
              {protectedEntries.length === 0 ? (
                <div className="text-[11px] text-slate-600 italic">
                  No manual edits or omissions recorded yet in this session.
                </div>
              ) : (
                <div className="max-h-48 overflow-y-auto grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-2">
                  {protectedEntries.map(entry => (
                    <div
                      key={entry.key}
                      className={`p-2.5 rounded-lg border flex items-center justify-between gap-2 ${
                        entry.isProtected
                          ? 'bg-white border-sky-300 text-slate-900'
                          : 'bg-slate-50 border-slate-200 text-slate-500'
                      }`}
                    >
                      <div className="min-w-0">
                        <div className="font-semibold truncate">
                          {entry.label}
                          {entry.year ? ` (FY ${entry.year})` : ''}
                        </div>
                        <div className="text-[10px] text-slate-500 font-mono">
                          Value: {typeof entry.value === 'number' ? fmtNum(entry.value) : String(entry.value)} · {entry.source}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => onToggleProtectedKey(entry.key, !entry.isProtected)}
                        className={`px-2 py-1 rounded text-[10px] font-semibold inline-flex items-center gap-1 shrink-0 border transition-colors ${
                          entry.isProtected
                            ? 'bg-sky-50 text-sky-800 border-sky-300 hover:bg-sky-100'
                            : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                        }`}
                      >
                        {entry.isProtected ? <Lock className="w-3 h-3" /> : <Unlock className="w-3 h-3" />}
                        <span>{entry.isProtected ? 'Protected' : 'Unlocked'}</span>
                      </button>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* Traced Discrepancies List */}
          {discrepancies.length > 0 && (
            <div className="space-y-2">
              <div className="text-xs font-bold text-slate-800 flex items-center justify-between">
                <span>Detected &amp; Traced Discrepancies ({discrepancies.length})</span>
                <span className="text-[11px] font-normal text-slate-500">
                  Flagged explicitly rather than silently plugging user entries
                </span>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                {discrepancies.map(disc => (
                  <div
                    key={disc.id}
                    className={`p-3 rounded-xl border text-xs space-y-1.5 ${
                      disc.severity === 'critical'
                        ? 'bg-white border-rose-300'
                        : 'bg-white border-amber-300'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <span className="font-bold text-slate-900">{disc.title}</span>
                      <span
                        className={`text-[10px] font-bold px-2 py-0.5 rounded uppercase shrink-0 ${
                          disc.severity === 'critical'
                            ? 'bg-rose-100 text-rose-800'
                            : 'bg-amber-100 text-amber-900'
                        }`}
                      >
                        {disc.severity}
                      </span>
                    </div>
                    <p className="text-[11px] text-slate-700">{disc.description}</p>
                    <div className="text-[11px] text-slate-600 grid grid-cols-1 gap-0.5 pt-1 border-t border-slate-100">
                      <div>
                        <strong className="text-slate-800">Originating Item:</strong> {disc.originatingItem}
                      </div>
                      <div>
                        <strong className="text-slate-800">Affected Statements:</strong>{' '}
                        {disc.affectedStatements.join(', ')}
                      </div>
                      <div className="font-mono text-[11px]">
                        Current: <span className="font-semibold">{fmtNum(disc.currentValue)}</span> · Expected:{' '}
                        <span className="font-semibold">{fmtNum(disc.expectedValue)}</span> · Variance:{' '}
                        <span className="font-bold text-rose-700">
                          {disc.variance > 0 ? `+${fmtNum(disc.variance)}` : fmtNum(disc.variance)}
                        </span>
                      </div>
                      {disc.requiresProtectedInputPermission && (
                        <div className="text-[10px] font-semibold text-sky-900 bg-sky-50 border border-sky-200 rounded px-2 py-1 mt-1 inline-flex items-center gap-1">
                          <Lock className="w-3 h-3 text-sky-700 shrink-0" />
                          <span>Protected input(s) involved — requires explicit approval to modify protected values.</span>
                        </div>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* AI Proposed Adjustments Review Matrix */}
          {aiResult && (
            <div className="p-4 rounded-xl bg-white border border-indigo-200 shadow-xs space-y-3">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pb-2.5 border-b border-slate-200">
                <div>
                  <div className="flex flex-wrap items-center gap-2">
                    <Sparkles className="w-4 h-4 text-indigo-600" />
                    <span className="text-xs font-bold text-slate-900">
                      AI Reconciliation Adjustment Proposals ({aiResult.proposals.length})
                    </span>
                    <span className="text-[10px] font-mono text-indigo-800 bg-indigo-50 border border-indigo-200 px-2 py-0.5 rounded">
                      {aiResult.modelUsed}
                    </span>
                  </div>
                  <p className="text-[11px] text-slate-600 mt-1">{aiResult.summary}</p>
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  {safePendingCount > 0 && (
                    <button
                      type="button"
                      onClick={onApproveAllSafeProposals}
                      className="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold inline-flex items-center gap-1.5 transition-colors shadow-xs"
                    >
                      <CheckCircle2 className="w-3.5 h-3.5" />
                      <span>Approve All Safe ({safePendingCount})</span>
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={onDismissAIResult}
                    className="px-2.5 py-1.5 rounded-lg bg-white hover:bg-slate-50 text-slate-600 border border-slate-300 text-xs font-medium"
                  >
                    Dismiss Review
                  </button>
                </div>
              </div>

              {aiResult.proposals.length === 0 ? (
                <div className="text-xs text-slate-600 bg-slate-50 border border-slate-200 rounded-lg p-3">
                  No adjustment proposals returned. Check unresolved issues below or inspect protected inputs.
                </div>
              ) : (
                <div className="space-y-2.5">
                  {aiResult.proposals.map(prop => {
                    const isEditing = editingProposalId === prop.id;
                    const effectiveProposed =
                      prop.status === 'modified' && prop.userModifiedValue !== undefined
                        ? prop.userModifiedValue
                        : prop.proposedValue;
                    const effectiveDelta = effectiveProposed - prop.originalValue;

                    return (
                      <div
                        key={prop.id}
                        className={`p-3.5 rounded-xl border text-xs space-y-2 transition-colors ${
                          prop.status === 'approved' || prop.status === 'modified'
                            ? 'bg-emerald-50/70 border-emerald-300'
                            : prop.status === 'rejected'
                            ? 'bg-slate-50 border-slate-200 opacity-65'
                            : prop.modifiesProtectedUserInput
                            ? 'bg-amber-50/60 border-amber-300'
                            : 'bg-slate-50/60 border-slate-200'
                        }`}
                      >
                        {/* Header row */}
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="font-mono font-bold text-[11px] bg-slate-900 text-white px-2 py-0.5 rounded">
                              FY {prop.year}
                            </span>
                            <span className="font-bold text-slate-900 text-sm">{prop.itemLabel}</span>
                            <span className="text-[10px] font-semibold uppercase tracking-wide text-slate-600 bg-white border border-slate-200 px-2 py-0.5 rounded">
                              {prop.statement}
                            </span>
                            {prop.modifiesProtectedUserInput && (
                              <span className="text-[10px] font-bold text-amber-950 bg-amber-200/85 border border-amber-400 px-2 py-0.5 rounded inline-flex items-center gap-1">
                                <Lock className="w-3 h-3" />
                                Protected User Input — Permission Required
                              </span>
                            )}
                            {prop.status !== 'pending' && (
                              <span
                                className={`text-[10px] font-bold uppercase px-2 py-0.5 rounded border ${
                                  prop.status === 'rejected'
                                    ? 'bg-slate-200 text-slate-700 border-slate-300'
                                    : 'bg-emerald-100 text-emerald-900 border-emerald-300'
                                }`}
                              >
                                {prop.status === 'modified' ? 'Modified & Applied' : prop.status}
                              </span>
                            )}
                          </div>

                          {/* Numeric Comparison Strip */}
                          <div className="flex flex-wrap items-center gap-3 font-mono text-xs tabular-nums">
                            <div>
                              <span className="font-sans text-[10px] text-slate-500 block">Original</span>
                              <span className="font-semibold text-slate-700">{fmtNum(prop.originalValue)}</span>
                            </div>
                            <span className="text-slate-400">→</span>
                            <div>
                              <span className="font-sans text-[10px] text-slate-500 block">Proposed</span>
                              <span className="font-bold text-indigo-800">{fmtNum(effectiveProposed)}</span>
                            </div>
                            <div
                              className={`px-2 py-0.5 rounded border font-bold ${
                                effectiveDelta >= 0
                                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                                  : 'bg-rose-50 text-rose-800 border-rose-200'
                              }`}
                            >
                              {effectiveDelta >= 0 ? `+${fmtNum(effectiveDelta)}` : fmtNum(effectiveDelta)}
                            </div>
                          </div>
                        </div>

                        {prop.modifiesProtectedUserInput && prop.permissionRequiredReason && (
                          <div className="p-2.5 rounded-lg bg-amber-100/75 border border-amber-300 text-[11px] text-amber-950">
                            <strong>Explicit Permission Needed:</strong> {prop.permissionRequiredReason}
                          </div>
                        )}

                        {/* Detailed Accounting Rationale & Formula Breakdown */}
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-2.5 text-[11px] text-slate-700 bg-white/90 border border-slate-200/80 rounded-lg p-3">
                          <div>
                            <strong className="text-slate-900 block">Reason:</strong>
                            <span>{prop.reason}</span>
                          </div>
                          <div>
                            <strong className="text-slate-900 block">Accounting Formula / Calculation:</strong>
                            <span className="font-mono text-[11px] text-slate-800">{prop.calculationExplanation}</span>
                          </div>
                          <div>
                            <strong className="text-slate-900 block">Affected Items:</strong>
                            <span>{prop.affectedItems.join(' · ') || 'Interconnected schedules'}</span>
                          </div>
                          <div>
                            <strong className="text-slate-900 block">Overall Statement Impact:</strong>
                            <span>{prop.overallImpact}</span>
                          </div>
                        </div>

                        {/* Action Bar */}
                        {prop.status === 'pending' && (
                          <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                            {isEditing ? (
                              <div className="flex flex-wrap items-center gap-2">
                                <input
                                  type="number"
                                  step="any"
                                  value={editDraftValue}
                                  onChange={e => setEditDraftValue(e.target.value)}
                                  className="w-36 px-2.5 py-1 rounded-lg border border-indigo-400 font-mono text-xs bg-white text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                  aria-label="Modify proposed value"
                                />
                                <button
                                  type="button"
                                  onClick={() => handleConfirmEdit(prop.id)}
                                  className="px-3 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white font-semibold inline-flex items-center gap-1"
                                >
                                  <Check className="w-3.5 h-3.5" />
                                  <span>Apply Modified Value</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingProposalId(null)}
                                  className="px-2.5 py-1 rounded-lg bg-white hover:bg-slate-100 text-slate-600 border border-slate-300 font-medium"
                                >
                                  Cancel
                                </button>
                              </div>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  onClick={() => onRejectProposal(prop.id)}
                                  className="px-3 py-1.5 rounded-lg bg-white hover:bg-rose-50 text-slate-700 hover:text-rose-800 border border-slate-300 font-semibold inline-flex items-center gap-1 transition-colors"
                                >
                                  <X className="w-3.5 h-3.5" />
                                  <span>Reject</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => handleStartEdit(prop)}
                                  className="px-3 py-1.5 rounded-lg bg-white hover:bg-slate-100 text-slate-800 border border-slate-300 font-semibold inline-flex items-center gap-1 transition-colors"
                                >
                                  <Edit3 className="w-3.5 h-3.5" />
                                  <span>Modify Value</span>
                                </button>
                                <button
                                  type="button"
                                  onClick={() => onApproveProposal(prop.id)}
                                  className={`px-3.5 py-1.5 rounded-lg text-white font-bold inline-flex items-center gap-1.5 shadow-xs transition-colors ${
                                    prop.modifiesProtectedUserInput
                                      ? 'bg-amber-600 hover:bg-amber-700'
                                      : 'bg-emerald-600 hover:bg-emerald-700'
                                  }`}
                                >
                                  <Check className="w-3.5 h-3.5" />
                                  <span>
                                    {prop.modifiesProtectedUserInput
                                      ? 'Grant Permission & Apply'
                                      : 'Approve & Apply'}
                                  </span>
                                </button>
                              </>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}

              {/* Unresolvable Issues Reported by AI */}
              {aiResult.unresolvedIssues.length > 0 && (
                <div className="p-3.5 rounded-xl bg-rose-50/85 border border-rose-300 space-y-2 text-xs">
                  <div className="font-bold text-rose-950 flex items-center gap-1.5">
                    <AlertTriangle className="w-4 h-4 text-rose-700" />
                    <span>Unresolvable Discrepancies Requiring Manual Review ({aiResult.unresolvedIssues.length})</span>
                  </div>
                  {aiResult.unresolvedIssues.map(issue => (
                    <div key={issue.id} className="p-2.5 rounded-lg bg-white border border-rose-200 space-y-1 text-[11px]">
                      <div className="font-bold text-slate-900">
                        {issue.year ? `FY ${issue.year}: ` : ''}
                        {issue.title}
                      </div>
                      <div className="text-slate-700">
                        <strong>Cause:</strong> {issue.cause}
                      </div>
                      {issue.blockedByProtectedInputs.length > 0 && (
                        <div className="text-sky-900">
                          <strong>Protected Inputs Involved:</strong> {issue.blockedByProtectedInputs.join(', ')}
                        </div>
                      )}
                      <div className="text-emerald-900">
                        <strong>Recommended Corrective Action:</strong> {issue.recommendedAction}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
