import React, { useState, useRef, useEffect } from 'react';
import {
  Upload,
  FileSpreadsheet,
  FileText,
  CheckCircle2,
  AlertTriangle,
  Play,
  RotateCcw,
  Lock,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  ShieldCheck,
  Sparkles,
  Trash2,
  Calculator,
  Download,
  SlidersHorizontal,
  Wand2,
  Loader2,
  X,
} from 'lucide-react';
import {
  CompanyProfile,
  DebtServiceCoverageYear,
  ParsedRepaymentSchedule,
  RepaymentInstallmentRow,
  RepaymentScheduleSnapshot,
  LoanIntegrationReport,
  LoanUserVerificationOverrides,
  AILoanAdjustmentResult,
} from '../types/financial';
import { ImplementScheduleResult } from '../services/financialEngine';
import {
  generateStandardRepaymentSchedule,
  getAttachedReferenceRepaymentSchedule,
  parseRepaymentScheduleText,
  parseScheduleNumber,
  parseUploadedRepaymentSchedule,
  rebuildScheduleSummaries,
  recalculateRepaymentSchedule,
} from '../services/repaymentScheduleParser';
import {
  exportRepaymentScheduleExcel,
  exportRepaymentScheduleWord,
  exportRepaymentSchedulePdf,
} from '../services/exportService';

interface RepaymentScheduleStudioProps {
  companyProfile: CompanyProfile;
  allModelYears: number[];
  parsedSchedule: ParsedRepaymentSchedule | null;
  onSetParsedSchedule: (schedule: ParsedRepaymentSchedule | null, options?: { preserveOverrides?: boolean }) => void;
  scheduleSnapshot: RepaymentScheduleSnapshot | null;
  isScheduleImplemented: boolean;
  lastImplementationResult: ImplementScheduleResult | null;
  debtServiceCoverage: DebtServiceCoverageYear[];
  scheduleImplOptions?: {
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
    alignCustomHistoricalToSchedule: boolean;
  };
  onUpdateScheduleImplOptions?: (opts: {
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
    alignCustomHistoricalToSchedule: boolean;
  }) => void;
  onImplementRepaymentSchedule: (options: {
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
    alignCustomHistoricalToSchedule?: boolean;
  }) => void;
  onRevertScheduleSnapshot: () => void;
  defaultInterestRatePct?: number;
  existingTotalDebtForRescheduling?: number;
  loanIntegrationReport?: LoanIntegrationReport;
  loanVerificationOverrides?: LoanUserVerificationOverrides;
  onUpdateLoanVerificationOverrides?: (next: LoanUserVerificationOverrides) => void;
  onApplyScheduleMetadataCorrections?: (corrections: LoanUserVerificationOverrides) => void;
  onImplementAILoanAdjustment?: (options: {
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
  }) => Promise<void> | void;
  isAILoanAdjustmentRunning?: boolean;
  aiLoanAdjustmentStatus?: string | null;
  aiLoanAdjustmentSuccess?: string | null;
  onDismissAILoanAdjustmentSuccess?: () => void;
  aiLoanAdjustmentError?: string | null;
  onDismissAILoanAdjustmentError?: () => void;
  aiLoanAdjustmentResult?: AILoanAdjustmentResult | null;
  isAIPeriodAnalysisRunning?: boolean;
  aiPeriodAnalysisStatus?: string | null;
  aiPeriodAnalysisError?: string | null;
  onRetryAIPeriodAnalysis?: () => void;
}

function fmtAmt(val: number): string {
  if (!Number.isFinite(val) || Math.abs(val) < 0.005) return '0';
  const hasCents = Math.abs(val - Math.round(val)) >= 0.005;
  return val.toLocaleString(undefined, hasCents
    ? { minimumFractionDigits: 2, maximumFractionDigits: 2 }
    : { maximumFractionDigits: 0 }
  );
}

const SAMPLE_PASTE_PLACEHOLDER = `Event Type\tEMI Date\tInst. Principal\tInst. Profit\tBalance\tTotal
Disbursement\t01/01/2027\t0.00\t0.00\t24,30,778.97\t0.00
Repayment 1\t01/02/2027\t26,297.85\t32,444.15\t24,04,481.12\t58,742.00
Repayment 2\t01/03/2027\t29,754.64\t28,987.36\t23,74,726.48\t58,742.00`;

export const RepaymentScheduleStudio: React.FC<RepaymentScheduleStudioProps> = ({
  companyProfile,
  allModelYears,
  parsedSchedule,
  onSetParsedSchedule,
  scheduleSnapshot,
  isScheduleImplemented,
  lastImplementationResult,
  debtServiceCoverage,
  scheduleImplOptions,
  onUpdateScheduleImplOptions,
  onImplementRepaymentSchedule,
  onRevertScheduleSnapshot,
  defaultInterestRatePct = 15.5,
  existingTotalDebtForRescheduling = 0,
  loanIntegrationReport,
  loanVerificationOverrides = {},
  onUpdateLoanVerificationOverrides,
  onApplyScheduleMetadataCorrections,
  onImplementAILoanAdjustment,
  isAILoanAdjustmentRunning = false,
  aiLoanAdjustmentStatus = null,
  aiLoanAdjustmentSuccess = null,
  onDismissAILoanAdjustmentSuccess,
  aiLoanAdjustmentError = null,
  onDismissAILoanAdjustmentError,
  aiLoanAdjustmentResult = null,
  isAIPeriodAnalysisRunning = false,
  aiPeriodAnalysisStatus = null,
  aiPeriodAnalysisError = null,
  onRetryAIPeriodAnalysis,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isParsing, setIsParsing] = useState(false);
  const [parseError, setParseError] = useState<string | null>(null);
  const [uploadConfirmation, setUploadConfirmation] = useState<string | null>(null);
  const [isDragActive, setIsDragActive] = useState(false);
  const [showPasteDrawer, setShowPasteDrawer] = useState(false);
  const [showGeneratorDrawer, setShowGeneratorDrawer] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [showInstallmentLedger, setShowInstallmentLedger] = useState(false);
  const [localImplOptions, setLocalImplOptions] = useState({
    autoIncludeScheduleYears: true,
    alignHistoricalScale: true,
    alignCustomHistoricalToSchedule: false,
  });
  const effectiveImplOptions = scheduleImplOptions ?? localImplOptions;
  const autoIncludeScheduleYears = effectiveImplOptions.autoIncludeScheduleYears;
  const alignHistoricalScale = effectiveImplOptions.alignHistoricalScale;
  const alignCustomHistoricalToSchedule = effectiveImplOptions.alignCustomHistoricalToSchedule;
  const updateImplOption = (patch: Partial<typeof localImplOptions>) => {
    const next = { ...effectiveImplOptions, ...patch };
    setLocalImplOptions(next);
    onUpdateScheduleImplOptions?.(next);
  };
  const [selectedFacilityId, setSelectedFacilityId] = useState<string>('consolidated');
  const [showRollForwardPanel, setShowRollForwardPanel] = useState<boolean>(true);
  const [showChecklistPanel, setShowChecklistPanel] = useState<boolean>(false);
  const [showAILoanPanel, setShowAILoanPanel] = useState<boolean>(true);
  const [missingCorrectionsDraft, setMissingCorrectionsDraft] = useState<{
    disbursementDateRaw?: string;
    originalLoanAmount?: string;
    openingOutstandingPrincipal?: string;
    rescheduledPrincipal?: string;
    firstInstallmentDateRaw?: string;
    expiryDateRaw?: string;
    interval?: string;
  }>({});

  const [genPrincipal, setGenPrincipal] = useState('2430778.97');
  const [genRatePct, setGenRatePct] = useState(defaultInterestRatePct.toFixed(2));
  const [genInstallments, setGenInstallments] = useState('60');
  const [genInterval, setGenInterval] = useState<'Monthly' | 'Quarterly' | 'Half-Yearly' | 'Yearly'>('Monthly');
  const [genDisbDate, setGenDisbDate] = useState('01/01/2027');
  const [genFirstDate, setGenFirstDate] = useState('01/01/2027');
  const [genGestationDays, setGenGestationDays] = useState('0');

  useEffect(() => {
    setSelectedFacilityId('consolidated');
    setMissingCorrectionsDraft({});
  }, [
    parsedSchedule?.metadata.sourceFileName,
    parsedSchedule?.metadata.uploadedAt,
    parsedSchedule?.metadata.parserMethod,
  ]);

  const handleFileSelected = async (file: File) => {
    setIsParsing(true);
    setParseError(null);
    setUploadConfirmation(null);
    try {
      const parsed = await parseUploadedRepaymentSchedule(
        file,
        companyProfile.financialYearEnd,
        allModelYears
      );
      const repCount = parsed.rows.filter(r => !r.isDisbursement).length;
      if (!parsed.isValid || repCount === 0) {
        const detail =
          parsed.validationErrors[0] ||
          'No valid repayment installment rows could be identified (requires Date, Principal, and Profit/Interest columns).';
        const preservedNote = parsedSchedule
          ? ` Your previously active schedule ("${parsedSchedule.metadata.sourceFileName}") remains unchanged.`
          : '';
        setParseError(`Could not validate "${file.name}": ${detail}${preservedNote}`);
        return;
      }

      onSetParsedSchedule(parsed);
      const yrStart = parsed.annualSummaries[0]?.financialYear ?? '-';
      const yrEnd = parsed.annualSummaries[parsed.annualSummaries.length - 1]?.financialYear ?? '-';
      setUploadConfirmation(
        `Uploaded schedule "${parsed.metadata.sourceFileName}" verified and activated (${repCount} installments across FY ${yrStart}–${yrEnd}, Total Principal ${companyProfile.reportingCurrency} ${fmtAmt(parsed.grandTotalPrincipal)}, Total Profit ${companyProfile.reportingCurrency} ${fmtAmt(parsed.grandTotalProfit)}).`
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to process the uploaded file.';
      const preservedNote = parsedSchedule
        ? ` Your previously active schedule ("${parsedSchedule.metadata.sourceFileName}") remains unchanged.`
        : '';
      setParseError(`${msg}${preservedNote}`);
    } finally {
      setIsParsing(false);
    }
  };

  const handleInputFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      handleFileSelected(file);
    }
    e.target.value = '';
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragActive(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      handleFileSelected(file);
    }
  };

  const handleLoadAttachedSchedule = () => {
    setParseError(null);
    setUploadConfirmation(null);
    const ref = getAttachedReferenceRepaymentSchedule(
      companyProfile.financialYearEnd,
      allModelYears
    );
    onSetParsedSchedule(ref);
  };

  const handleParsePastedText = () => {
    if (!pasteText.trim()) {
      setParseError('Paste tab-separated or CSV schedule rows before parsing.');
      return;
    }
    setParseError(null);
    setUploadConfirmation(null);
    const parsed = parseRepaymentScheduleText(
      pasteText,
      companyProfile.financialYearEnd,
      allModelYears,
      'Pasted Client Schedule'
    );
    const repCount = parsed.rows.filter(r => !r.isDisbursement).length;
    if (!parsed.isValid || repCount === 0) {
      const detail =
        parsed.validationErrors[0] ||
        'No valid installment rows found in pasted text. Verify EMI Date, Principal, and Profit columns.';
      setParseError(`${detail}${parsedSchedule ? ` Your previously active schedule ("${parsedSchedule.metadata.sourceFileName}") remains unchanged.` : ''}`);
      return;
    }
    onSetParsedSchedule(parsed);
    setUploadConfirmation(
      `Pasted schedule verified and activated (${repCount} installments, Total Principal ${companyProfile.reportingCurrency} ${fmtAmt(parsed.grandTotalPrincipal)}).`
    );
    setShowPasteDrawer(false);
  };

  const handleDateFormatChange = (fmt: 'DD/MM/YYYY' | 'MM/DD/YYYY') => {
    if (!parsedSchedule) return;
    const rebuilt = rebuildScheduleSummaries(
      parsedSchedule.rows,
      parsedSchedule.metadata,
      companyProfile.financialYearEnd,
      allModelYears,
      fmt
    );
    onSetParsedSchedule(rebuilt, { preserveOverrides: true });
  };

  const handleUpdateInstallmentCell = (
    rowId: string,
    field:
      | 'instPrincipal'
      | 'instProfit'
      | 'gestationPayment'
      | 'overdueGestation'
      | 'overdueProfit'
      | 'emiDateRaw',
    rawVal: string
  ) => {
    if (!parsedSchedule) return;
    const nextRows: RepaymentInstallmentRow[] = parsedSchedule.rows.map(r => {
      if (r.id !== rowId) return r;
      if (field === 'emiDateRaw') {
        return { ...r, emiDateRaw: rawVal.trim() };
      }
      const numVal = Math.max(0, parseScheduleNumber(rawVal));
      const updated = { ...r, [field]: numVal };
      updated.totalInstallment = Number(
        (
          updated.instPrincipal +
          updated.instProfit +
          (updated.gestationPayment || 0) +
          (updated.overdueGestation || 0) +
          (updated.overdueProfit || 0)
        ).toFixed(2)
      );
      return updated;
    });

    const rebuilt = recalculateRepaymentSchedule(
      { ...parsedSchedule, rows: nextRows },
      companyProfile.financialYearEnd,
      allModelYears,
      parsedSchedule.metadata.dateFormatDetected === 'MM/DD/YYYY' ? 'MM/DD/YYYY' : 'DD/MM/YYYY'
    );
    onSetParsedSchedule(rebuilt, { preserveOverrides: true });
  };

  const handleAutoRecalculateAll = () => {
    if (!parsedSchedule) return;
    const recalculated = recalculateRepaymentSchedule(
      parsedSchedule,
      companyProfile.financialYearEnd,
      allModelYears,
      parsedSchedule.metadata.dateFormatDetected === 'MM/DD/YYYY' ? 'MM/DD/YYYY' : 'DD/MM/YYYY'
    );
    onSetParsedSchedule(recalculated, { preserveOverrides: true });
  };

  const handleGenerateSchedule = () => {
    setParseError(null);
    const principal = Math.max(1000, parseScheduleNumber(genPrincipal) || 2430778.97);
    const rate = Math.max(0, parseFloat(genRatePct) || 15.5);
    const count = Math.max(1, Math.round(parseFloat(genInstallments) || 60));
    const gest = Math.max(0, Math.round(parseFloat(genGestationDays) || 0));
    const generated = generateStandardRepaymentSchedule({
      investmentMade: principal,
      annualProfitRatePct: rate,
      numberOfInstallments: count,
      interval: genInterval,
      disbursementDateRaw: genDisbDate.trim() || '01/01/2027',
      firstInstallmentDateRaw: genFirstDate.trim() || genDisbDate.trim() || '01/01/2027',
      gestationPeriodDays: gest,
      financialYearEnd: companyProfile.financialYearEnd,
      selectedModelYears: allModelYears,
    });
    onSetParsedSchedule(generated);
    setUploadConfirmation(
      `Generated schedule verified and activated (${count} installments @ ${rate.toFixed(2)}%, Principal ${companyProfile.reportingCurrency} ${fmtAmt(generated.grandTotalPrincipal)}).`
    );
    setShowGeneratorDrawer(false);
  };

  const coveredYearsCount = debtServiceCoverage.filter(d => d.isScheduleCovered).length;
  const histDscrRows = debtServiceCoverage.filter(d => !d.isProjected && d.totalDebtService > 0);
  const projDscrRows = debtServiceCoverage.filter(d => d.isProjected && d.totalDebtService > 0);
  const minHistDscr = histDscrRows.length > 0 ? Math.min(...histDscrRows.map(r => r.ebitdaDscr)) : null;
  const minProjDscr = projDscrRows.length > 0 ? Math.min(...projDscrRows.map(r => r.ebitdaDscr)) : null;

  const facilities = parsedSchedule?.facilities || [];
  const activeFacility =
    facilities.length > 1 && selectedFacilityId !== 'consolidated'
      ? facilities.find(f => f.facilityId === selectedFacilityId) || null
      : null;

  const displayedSummaries = activeFacility
    ? activeFacility.annualSummaries
    : parsedSchedule?.annualSummaries || [];
  const displayedRows = activeFacility
    ? activeFacility.rows
    : parsedSchedule?.rows || [];
  const displayedTotalPrincipal = activeFacility
    ? activeFacility.grandTotalPrincipal
    : parsedSchedule?.grandTotalPrincipal || 0;
  const displayedTotalProfit = activeFacility
    ? activeFacility.grandTotalProfit
    : parsedSchedule?.grandTotalProfit || 0;
  const displayedTotalDebtService = activeFacility
    ? activeFacility.grandTotalDebtService
    : parsedSchedule?.grandTotalDebtService || 0;
  const displayedClosingBalance = activeFacility
    ? activeFacility.closingBalance
    : parsedSchedule?.closingBalance ?? 0;

  const handleApplyDraftCorrections = () => {
    if (!onApplyScheduleMetadataCorrections) return;
    const patch: LoanUserVerificationOverrides = {};
    if (missingCorrectionsDraft.disbursementDateRaw?.trim()) {
      patch.disbursementDateRaw = missingCorrectionsDraft.disbursementDateRaw.trim();
    }
    if (missingCorrectionsDraft.originalLoanAmount !== undefined && missingCorrectionsDraft.originalLoanAmount !== '') {
      patch.originalLoanAmount = Math.max(0, parseScheduleNumber(missingCorrectionsDraft.originalLoanAmount));
    }
    if (missingCorrectionsDraft.openingOutstandingPrincipal !== undefined && missingCorrectionsDraft.openingOutstandingPrincipal !== '') {
      patch.openingOutstandingPrincipal = Math.max(0, parseScheduleNumber(missingCorrectionsDraft.openingOutstandingPrincipal));
    }
    if (missingCorrectionsDraft.rescheduledPrincipal !== undefined && missingCorrectionsDraft.rescheduledPrincipal !== '') {
      patch.rescheduledPrincipal = Math.max(0, parseScheduleNumber(missingCorrectionsDraft.rescheduledPrincipal));
    }
    if (missingCorrectionsDraft.firstInstallmentDateRaw?.trim()) {
      patch.firstInstallmentDateRaw = missingCorrectionsDraft.firstInstallmentDateRaw.trim();
    }
    if (missingCorrectionsDraft.expiryDateRaw?.trim()) {
      patch.expiryDateRaw = missingCorrectionsDraft.expiryDateRaw.trim();
    }
    if (missingCorrectionsDraft.interval?.trim()) {
      patch.interval = missingCorrectionsDraft.interval.trim();
    }
    onApplyScheduleMetadataCorrections(patch);
    setMissingCorrectionsDraft({});
  };

  return (
    <div className="bg-white/92 backdrop-blur-md border border-slate-200/90 rounded-2xl p-5 space-y-5 shadow-sm">
      {/* Studio Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div className="space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <FileSpreadsheet className="w-5 h-5 text-emerald-600" />
            <h3 className="text-base font-bold text-slate-900 tracking-tight">
              Repayment Schedule Upload, Extraction &amp; Statement Optimization
            </h3>
            {isScheduleImplemented && (
              <span className="text-[10px] font-mono font-bold uppercase tracking-wider px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-300 inline-flex items-center gap-1">
                <Lock className="w-3 h-3" />
                Implemented ({coveredYearsCount}Y Locked)
              </span>
            )}
          </div>
          <p className="text-xs text-slate-600">
            Upload a client repayment schedule (PDF, Excel, CSV, or scanned image). Exact annual{' '}
            <strong className="text-slate-900">Inst. Principal</strong> populates{' '}
            <strong className="text-emerald-700">Repayment from Borrowings &amp; Financing</strong> and exact annual{' '}
            <strong className="text-slate-900">Inst. Profit</strong> populates{' '}
            <strong className="text-amber-800">Finance Cost</strong>, then optimizes projected cash flows for sustainable servicing.
          </p>
        </div>

        {/* Safe Fallbacks & Revert Action Strip */}
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleLoadAttachedSchedule}
            className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-sky-50 hover:bg-sky-100 text-sky-800 border border-sky-300 transition-colors flex items-center gap-1.5"
          >
            <FileText className="w-3.5 h-3.5" />
            Load Client ABABIL Schedule (2027–2032)
          </button>

          <button
            type="button"
            onClick={() => {
              setShowGeneratorDrawer(!showGeneratorDrawer);
              if (!showGeneratorDrawer) setShowPasteDrawer(false);
            }}
            className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition-colors flex items-center gap-1.5 ${
              showGeneratorDrawer
                ? 'bg-emerald-600 text-white border-emerald-600'
                : 'bg-white hover:bg-slate-50 text-slate-700 border-slate-300'
            }`}
          >
            <SlidersHorizontal className="w-3.5 h-3.5" />
            Generate Schedule
          </button>

          <button
            type="button"
            onClick={() => {
              setShowPasteDrawer(!showPasteDrawer);
              if (!showPasteDrawer) setShowGeneratorDrawer(false);
            }}
            className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition-colors flex items-center gap-1.5 ${
              showPasteDrawer
                ? 'bg-indigo-600 text-white border-indigo-600'
                : 'bg-white hover:bg-slate-50 text-slate-700 border-slate-300'
            }`}
          >
            <ClipboardPaste className="w-3.5 h-3.5" />
            Paste Schedule Table
          </button>

          {scheduleSnapshot && (
            <button
              type="button"
              onClick={onRevertScheduleSnapshot}
              className="px-3 py-1.5 rounded-lg text-xs font-semibold bg-amber-50 hover:bg-amber-100 text-amber-900 border border-amber-300 transition-colors flex items-center gap-1.5"
              title={`Revert financial model to snapshot captured at ${new Date(scheduleSnapshot.capturedAt).toLocaleTimeString()}`}
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Revert to Pre-Schedule Snapshot
            </button>
          )}
        </div>
      </div>

      {/* File Upload Dropzone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragActive(true);
        }}
        onDragLeave={() => setIsDragActive(false)}
        onDrop={handleDrop}
        className={`border-2 border-dashed rounded-xl p-5 transition-all flex flex-col sm:flex-row items-center justify-between gap-4 ${
          isDragActive
            ? 'border-emerald-500 bg-emerald-50/70'
            : 'border-slate-300 bg-slate-50/80 hover:border-slate-400'
        }`}
      >
        <div className="flex items-center gap-3.5">
          <div className="w-10 h-10 rounded-xl bg-emerald-50 border border-emerald-200 flex items-center justify-center text-emerald-700 shrink-0">
            <Upload className="w-5 h-5" />
          </div>
          <div className="text-xs">
            <div className="font-bold text-slate-900">
              {isParsing
                ? 'Reading & extracting repayment schedule rows...'
                : 'Drop Client Repayment Schedule here or browse file'}
            </div>
            <div className="text-slate-600 mt-0.5">
              Supports <span className="font-mono text-slate-800 font-medium">.pdf</span>,{' '}
              <span className="font-mono text-slate-800 font-medium">.xlsx / .xls</span>,{' '}
              <span className="font-mono text-slate-800 font-medium">.csv / .txt</span>, and scanned{' '}
              <span className="font-mono text-slate-800 font-medium">.png / .jpg</span> schedules (Fiscal Year End:{' '}
              <strong className="text-slate-900">{companyProfile.financialYearEnd}</strong>)
            </div>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <input
            ref={fileInputRef}
            type="file"
            accept=".pdf,.xlsx,.xls,.csv,.txt,.png,.jpg,.jpeg,.webp"
            onChange={handleInputFileChange}
            className="hidden"
          />
          <button
            type="button"
            disabled={isParsing}
            onClick={() => fileInputRef.current?.click()}
            className="px-4 py-2 rounded-lg text-xs font-bold bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white transition-colors shadow-sm"
          >
            {isParsing ? 'Extracting...' : 'Upload Repayment Schedule'}
          </button>

          {parsedSchedule && (
            <button
              type="button"
              onClick={() => {
                onSetParsedSchedule(null);
                setParseError(null);
                setUploadConfirmation(null);
              }}
              className="p-2 rounded-lg text-slate-500 hover:text-rose-600 hover:bg-rose-50 bg-white border border-slate-300 transition-colors"
              title="Clear uploaded schedule preview"
            >
              <Trash2 className="w-4 h-4" />
            </button>
          )}
        </div>
      </div>

      {/* Paste Table / CSV Safe Fallback Drawer */}
      {showPasteDrawer && (
        <div className="p-4 bg-indigo-50/50 border border-indigo-200 rounded-xl space-y-3 text-xs">
          <div className="flex items-center justify-between">
            <span className="font-bold text-indigo-900">
              Safe Fallback: Paste Repayment Schedule Table (Tab-Separated or CSV)
            </span>
            <span className="text-[11px] text-slate-600">
              Requires EMI Date, Inst. Principal &amp; Inst. Profit columns
            </span>
          </div>
          <textarea
            value={pasteText}
            onChange={(e) => setPasteText(e.target.value)}
            rows={5}
            placeholder={SAMPLE_PASTE_PLACEHOLDER}
            className="w-full bg-white border border-slate-300 rounded-lg p-3 text-xs font-mono text-slate-900 placeholder-slate-400 focus:outline-none focus:border-emerald-600 focus:ring-1 focus:ring-emerald-500"
          />
          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowPasteDrawer(false)}
              className="px-3 py-1.5 rounded-lg text-xs text-slate-700 hover:text-slate-900 bg-white hover:bg-slate-50 border border-slate-300"
            >
              Close
            </button>
            <button
              type="button"
              onClick={handleParsePastedText}
              className="px-4 py-1.5 rounded-lg text-xs font-bold bg-indigo-600 hover:bg-indigo-500 text-white"
            >
              Parse Pasted Schedule
            </button>
          </div>
        </div>
      )}

      {/* Automated Schedule Generator Drawer */}
      {showGeneratorDrawer && (
        <div className="p-4 bg-emerald-50/55 border border-emerald-200 rounded-xl space-y-3 text-xs">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="font-bold text-emerald-950">
              Generate Automated Amortization Schedule (Exact 9-Column Uploaded Format)
            </span>
            <div className="flex flex-wrap items-center gap-2">
              {existingTotalDebtForRescheduling > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setGenPrincipal(String(existingTotalDebtForRescheduling));
                    setGenRatePct(defaultInterestRatePct.toFixed(2));
                  }}
                  className="px-2.5 py-1 rounded-md bg-white hover:bg-amber-50 border border-amber-300 text-amber-900 font-semibold text-[11px] transition-colors"
                >
                  Load Existing Loans ({companyProfile.reportingCurrency} {fmtAmt(existingTotalDebtForRescheduling)}) @ {defaultInterestRatePct.toFixed(2)}%
                </button>
              )}
              <span className="text-[11px] text-emerald-800">
                Computes exact installments, running Balance, and zero closing balance
              </span>
            </div>
          </div>
          <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-2.5">
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Investment Made</span>
              <input
                type="number"
                step="0.01"
                value={genPrincipal}
                onChange={(e) => setGenPrincipal(e.target.value)}
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Profit Rate (% p.a.)</span>
              <input
                type="number"
                step="0.05"
                value={genRatePct}
                onChange={(e) => setGenRatePct(e.target.value)}
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Installments</span>
              <input
                type="number"
                min="1"
                value={genInstallments}
                onChange={(e) => setGenInstallments(e.target.value)}
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Interval</span>
              <select
                value={genInterval}
                onChange={(e) => setGenInterval(e.target.value as 'Monthly' | 'Quarterly' | 'Half-Yearly' | 'Yearly')}
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs text-slate-900"
              >
                <option value="Monthly">Monthly</option>
                <option value="Quarterly">Quarterly</option>
                <option value="Half-Yearly">Half-Yearly</option>
                <option value="Yearly">Yearly</option>
              </select>
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Disbursement Date</span>
              <input
                type="text"
                value={genDisbDate}
                onChange={(e) => setGenDisbDate(e.target.value)}
                placeholder="01/01/2027"
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">1st Inst. Date</span>
              <input
                type="text"
                value={genFirstDate}
                onChange={(e) => setGenFirstDate(e.target.value)}
                placeholder="01/01/2027"
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
            <label className="flex flex-col gap-1">
              <span className="text-[10px] font-semibold text-slate-600">Gestation (Days)</span>
              <input
                type="number"
                min="0"
                value={genGestationDays}
                onChange={(e) => setGenGestationDays(e.target.value)}
                className="bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900"
              />
            </label>
          </div>
          <div className="flex items-center justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowGeneratorDrawer(false)}
              className="px-3 py-1.5 rounded-lg text-xs text-slate-700 bg-white hover:bg-slate-50 border border-slate-300"
            >
              Close
            </button>
            <button
              type="button"
              onClick={handleGenerateSchedule}
              className="px-4 py-1.5 rounded-lg text-xs font-bold bg-emerald-600 hover:bg-emerald-500 text-white"
            >
              Build Automated Schedule
            </button>
          </div>
        </div>
      )}

      {/* Parse Error Banner */}
      {parseError && (
        <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-300 text-rose-800 text-xs flex items-start justify-between gap-2.5">
          <div className="flex items-start gap-2.5">
            <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
            <div>
              <span className="font-bold">Upload Validation Error: </span>
              <span>{parseError}</span>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setParseError(null)}
            className="text-rose-600 hover:text-rose-900 p-0.5 rounded"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Upload Confirmation Banner */}
      {uploadConfirmation && (
        <div className="p-3.5 rounded-xl bg-emerald-50 border border-emerald-300 text-emerald-950 text-xs flex items-start justify-between gap-2.5">
          <div className="flex items-start gap-2.5">
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
            <div>
              <span className="font-bold">Schedule Extracted &amp; Synchronized: </span>
              <span>{uploadConfirmation}</span>
            </div>
          </div>
          <button
            type="button"
            onClick={() => setUploadConfirmation(null)}
            className="text-emerald-700 hover:text-emerald-950 p-0.5 rounded"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Extracted Schedule Preview, Validation & Implement CTA */}
      {parsedSchedule && (
        <div className="space-y-4 border-t border-slate-200 pt-4">
          {/* Active Data Source Verification Strip */}
          {(() => {
            const pm = parsedSchedule.metadata.parserMethod;
            const isDefaultRef = pm === 'ababil-reference';
            const sourceLabel = isDefaultRef
              ? 'Built-in Default Reference (ABABIL)'
              : pm === 'manual-paste'
              ? 'User Pasted Schedule'
              : pm === 'generated'
              ? 'Generated Amortization Schedule'
              : 'Active User-Uploaded Schedule';
            const repRowsCount = parsedSchedule.rows.filter(r => !r.isDisbursement).length;
            const firstYr = parsedSchedule.annualSummaries[0]?.financialYear ?? '-';
            const lastYr = parsedSchedule.annualSummaries[parsedSchedule.annualSummaries.length - 1]?.financialYear ?? '-';
            const dispRate =
              loanVerificationOverrides.applicableInterestRatePct ??
              parsedSchedule.metadata.annualProfitRatePct ??
              parsedSchedule.metadata.impliedAnnualProfitRatePct ??
              defaultInterestRatePct;
            return (
              <div
                className={`px-3.5 py-2.5 rounded-xl border text-xs flex flex-wrap items-center justify-between gap-2 ${
                  isDefaultRef
                    ? 'bg-sky-50/85 border-sky-300 text-sky-950'
                    : 'bg-emerald-50/80 border-emerald-300 text-emerald-950'
                }`}
              >
                <div className="flex flex-wrap items-center gap-2">
                  <span
                    className={`px-2 py-0.5 rounded text-[10px] font-bold uppercase tracking-wider border ${
                      isDefaultRef
                        ? 'bg-sky-100 text-sky-900 border-sky-300'
                        : 'bg-emerald-600 text-white border-emerald-600'
                    }`}
                  >
                    {sourceLabel}
                  </span>
                  <span className="font-mono font-bold">{parsedSchedule.metadata.sourceFileName}</span>
                  <span className="text-[11px] opacity-80">
                    ({pm} · {repRowsCount} installments · FY {firstYr}–{lastYr} · {dispRate.toFixed(2)}% p.a.
                    {parsedSchedule.metadata.effectiveDate ? ` · Eff. ${parsedSchedule.metadata.effectiveDate}` : ''})
                  </span>
                </div>
                {parsedSchedule.metadata.uploadedAt && (
                  <span className="text-[10px] font-mono opacity-75">
                    Loaded {new Date(parsedSchedule.metadata.uploadedAt).toLocaleTimeString()}
                  </span>
                )}
              </div>
            );
          })()}
          {/* Metadata KPI Bar */}
          <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 text-xs">
            <div className="p-3 bg-slate-50/90 border border-slate-200 rounded-xl">
              <div className="text-[10px] text-slate-500 uppercase tracking-wider font-semibold">Source File</div>
              <div className="font-semibold text-slate-900 truncate mt-0.5" title={parsedSchedule.metadata.sourceFileName}>
                {parsedSchedule.metadata.sourceFileName}
              </div>
              <div className="text-[10px] text-emerald-700 font-mono font-semibold mt-0.5">
                {parsedSchedule.rows.filter(r => !r.isDisbursement).length} Installments
              </div>
            </div>

            <div className="p-3 bg-slate-50/90 border border-slate-200 rounded-xl">
              <div className="text-[10px] text-slate-500 uppercase tracking-wider font-semibold">Facility / Principal</div>
              <div className="font-mono font-bold text-slate-900 tabular-nums mt-0.5">
                {companyProfile.reportingCurrency} {fmtAmt(parsedSchedule.metadata.investmentMade || parsedSchedule.grandTotalPrincipal)}
              </div>
              <div className="text-[10px] text-slate-500 mt-0.5">
                {parsedSchedule.metadata.interval || 'Monthly'}
              </div>
            </div>

            <div className="p-3 bg-rose-50/75 border border-rose-200 rounded-xl">
              <div className="text-[10px] text-rose-800 uppercase tracking-wider font-semibold">Total Inst. Principal</div>
              <div className="font-mono font-bold text-rose-700 tabular-nums mt-0.5">
                {companyProfile.reportingCurrency} {fmtAmt(parsedSchedule.grandTotalPrincipal)}
              </div>
              <div className="text-[10px] text-slate-600 mt-0.5">→ Borrowings Repayment</div>
            </div>

            <div className="p-3 bg-amber-50/80 border border-amber-200 rounded-xl">
              <div className="text-[10px] text-amber-900 uppercase tracking-wider font-semibold">Total Inst. Profit</div>
              <div className="font-mono font-bold text-amber-800 tabular-nums mt-0.5">
                {companyProfile.reportingCurrency} {fmtAmt(parsedSchedule.grandTotalProfit)}
              </div>
              <div className="text-[10px] text-slate-600 mt-0.5">→ Finance Cost</div>
            </div>

            <div className="p-3 bg-sky-50/75 border border-sky-200 rounded-xl">
              <div className="text-[10px] text-sky-800 uppercase tracking-wider font-semibold">Schedule Horizon</div>
              <div className="font-mono font-bold text-sky-800 mt-0.5">
                {parsedSchedule.annualSummaries[0]?.financialYear ?? '-'} –{' '}
                {parsedSchedule.annualSummaries[parsedSchedule.annualSummaries.length - 1]?.financialYear ?? '-'}
              </div>
              <div className="text-[10px] text-slate-600 mt-0.5">
                {parsedSchedule.annualSummaries.length} Financial Years
              </div>
            </div>

            <div className="p-3 bg-slate-50/90 border border-slate-200 rounded-xl">
              <label className="text-[10px] text-slate-500 uppercase tracking-wider font-semibold block">Date Format</label>
              <select
                value={parsedSchedule.metadata.dateFormatDetected === 'MM/DD/YYYY' ? 'MM/DD/YYYY' : 'DD/MM/YYYY'}
                onChange={(e) => handleDateFormatChange(e.target.value as 'DD/MM/YYYY' | 'MM/DD/YYYY')}
                className="mt-1 w-full bg-white border border-slate-300 rounded px-2 py-1 text-xs font-mono text-slate-900 focus:outline-none focus:ring-1 focus:ring-emerald-500"
              >
                <option value="DD/MM/YYYY">DD/MM/YYYY</option>
                <option value="MM/DD/YYYY">MM/DD/YYYY</option>
              </select>
            </div>
          </div>

          {/* Uploaded Format 2-Column Metadata Header Block + Export Strip */}
          <div className="bg-slate-50/95 border border-slate-200 rounded-xl p-3.5 text-xs space-y-2.5">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-2">
              <div className="font-bold text-slate-900 flex items-center gap-2">
                <span>Repayment Schedule Header Parameters</span>
                <span className="text-[10px] font-mono text-slate-500 font-normal">
                  ({parsedSchedule.metadata.sourceFileName})
                </span>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={handleAutoRecalculateAll}
                  className="px-2.5 py-1 rounded-md text-[11px] font-semibold bg-white hover:bg-emerald-50 text-emerald-800 border border-emerald-300 inline-flex items-center gap-1 transition-colors"
                  title="Auto-calculate row Totals, running Balances, and annual sums"
                >
                  <Calculator className="w-3 h-3" />
                  Auto-Calculate Balances &amp; Totals
                </button>
                <button
                  type="button"
                  onClick={() => exportRepaymentScheduleExcel(companyProfile, parsedSchedule, debtServiceCoverage, undefined, loanIntegrationReport)}
                  className="px-2.5 py-1 rounded-md text-[11px] font-semibold bg-emerald-600 hover:bg-emerald-500 text-white inline-flex items-center gap-1 transition-colors"
                >
                  <Download className="w-3 h-3" />
                  .XLSX
                </button>
                <button
                  type="button"
                  onClick={() => void exportRepaymentScheduleWord(companyProfile, parsedSchedule, debtServiceCoverage, undefined, loanIntegrationReport)}
                  className="px-2.5 py-1 rounded-md text-[11px] font-semibold bg-blue-600 hover:bg-blue-500 text-white inline-flex items-center gap-1 transition-colors"
                >
                  <Download className="w-3 h-3" />
                  .DOCX
                </button>
                <button
                  type="button"
                  onClick={() => exportRepaymentSchedulePdf(companyProfile, parsedSchedule, debtServiceCoverage, undefined, loanIntegrationReport)}
                  className="px-2.5 py-1 rounded-md text-[11px] font-semibold bg-rose-600 hover:bg-rose-500 text-white inline-flex items-center gap-1 transition-colors"
                >
                  <Download className="w-3 h-3" />
                  .PDF
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-x-6 gap-y-1.5 font-mono text-[11px]">
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Original Loan Amount :</span>
                <span className="text-slate-900 font-semibold">
                  {parsedSchedule.metadata.originalLoanAmount !== undefined
                    ? `${companyProfile.reportingCurrency} ${fmtAmt(parsedSchedule.metadata.originalLoanAmount)}`
                    : 'Not Stated'}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Opening Outstanding Principal :</span>
                <span className="text-slate-900 font-semibold">
                  {parsedSchedule.metadata.openingOutstandingPrincipal !== undefined
                    ? `${companyProfile.reportingCurrency} ${fmtAmt(parsedSchedule.metadata.openingOutstandingPrincipal)}`
                    : 'Not Stated'}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Rescheduled Principal / Inv. Made :</span>
                <span className="font-bold text-slate-900">
                  {companyProfile.reportingCurrency}{' '}
                  {fmtAmt(parsedSchedule.metadata.rescheduledPrincipal ?? parsedSchedule.metadata.investmentMade ?? parsedSchedule.grandTotalPrincipal)}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Disbursement / Effective Date :</span>
                <span className="text-slate-900">
                  {parsedSchedule.metadata.effectiveDate || parsedSchedule.metadata.disbursementDate || 'Missing'}
                  {loanIntegrationReport?.reconciliation.effectiveFinancialYear && (
                    <span className="ml-1.5 text-[10px] font-sans font-bold text-sky-700">
                      (FY {loanIntegrationReport.reconciliation.effectiveFinancialYear})
                    </span>
                  )}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Installment Frequency :</span>
                <span className="text-slate-900">{parsedSchedule.metadata.interval || 'Monthly'}</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Repayment Commencement :</span>
                <span className="text-slate-900">
                  {parsedSchedule.metadata.firstInstallmentDate || parsedSchedule.rows.find(r => !r.isDisbursement)?.emiDateRaw || '-'}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Number of Installments :</span>
                <span className="text-slate-900">
                  {parsedSchedule.metadata.numberOfInstallments ?? parsedSchedule.rows.filter(r => !r.isDisbursement).length}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Final Maturity / Expiry Date :</span>
                <span className="text-slate-900">
                  {parsedSchedule.metadata.expiryDate || [...parsedSchedule.rows].reverse().find(r => !r.isDisbursement)?.emiDateRaw || '-'}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Total Scheduled Debt Service :</span>
                <span className="font-bold text-slate-900">
                  {companyProfile.reportingCurrency} {fmtAmt(parsedSchedule.grandTotalDebtService)}
                </span>
              </div>
              <div className="flex justify-between border-b border-slate-200/70 py-0.5">
                <span className="font-sans text-slate-600 font-semibold">Applicable Interest Rate :</span>
                <span className="font-bold text-emerald-800">
                  {(
                    loanVerificationOverrides.applicableInterestRatePct ??
                    parsedSchedule.metadata.annualProfitRatePct ??
                    parsedSchedule.metadata.impliedAnnualProfitRatePct ??
                    defaultInterestRatePct
                  ).toFixed(2)}% p.a.
                  <span className="ml-1 text-[10px] font-sans font-normal text-slate-500">
                    ({loanVerificationOverrides.applicableInterestRatePct !== undefined
                      ? 'Verified'
                      : parsedSchedule.metadata.annualProfitRatePct !== undefined
                      ? 'Header'
                      : parsedSchedule.metadata.impliedAnnualProfitRatePct !== undefined
                      ? `Implied · ${parsedSchedule.metadata.interestBasisDetected || 'Periodic'}`
                      : 'Default'})
                  </span>
                </span>
              </div>
            </div>

            {/* Pre-Effective Date Exclusion Control & Effective FY Timing Badge */}
            {(parsedSchedule.preEffectiveDateRowsCount ?? 0) > 0 || loanIntegrationReport?.reconciliation.effectiveFinancialYear ? (
              <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px]">
                <div className="flex flex-wrap items-center gap-2">
                  {loanIntegrationReport?.reconciliation.effectiveFinancialYear && (
                    <span className="px-2 py-0.5 rounded bg-sky-50 text-sky-900 border border-sky-200 font-semibold">
                      Timing: {loanIntegrationReport.reconciliation.timingClassification.replace(/_/g, ' ').toUpperCase()} (FY {loanIntegrationReport.reconciliation.effectiveFinancialYear} · {companyProfile.financialYearEnd})
                    </span>
                  )}
                  {(parsedSchedule.preEffectiveDateRowsCount ?? 0) > 0 && (
                    <span className="px-2 py-0.5 rounded bg-amber-50 text-amber-900 border border-amber-300 font-medium">
                      {parsedSchedule.preEffectiveDateRowsCount} installment row(s) dated before Effective Date ({parsedSchedule.metadata.effectiveDateISO}) — {!parsedSchedule.includePreEffectiveRows ? 'Excluded' : 'Included'}
                    </span>
                  )}
                </div>
                {(parsedSchedule.preEffectiveDateRowsCount ?? 0) > 0 && onUpdateLoanVerificationOverrides && (
                  <label className="inline-flex items-center gap-1.5 cursor-pointer font-semibold text-slate-700">
                    <input
                      type="checkbox"
                      checked={Boolean(parsedSchedule.includePreEffectiveRows)}
                      onChange={(e) =>
                        onUpdateLoanVerificationOverrides({
                          ...loanVerificationOverrides,
                          includePreEffectiveRows: e.target.checked,
                        })
                      }
                      className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500"
                    />
                    <span>Include pre-effective rows (not recommended)</span>
                  </label>
                )}
              </div>
            ) : null}
          </div>

          {/* Missing or Ambiguous Fields Verification Prompt (Never Fabricates Data) */}
          {(parsedSchedule.missingOrAmbiguousFields?.length ?? 0) > 0 && (
            <div className="p-4 bg-amber-50/90 border border-amber-300 rounded-xl space-y-3 text-xs">
              <div className="flex items-start gap-2">
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold text-amber-950">
                    Missing or Ambiguous Schedule Information ({parsedSchedule.missingOrAmbiguousFields!.length} Field(s))
                  </div>
                  <p className="text-[11px] text-amber-900 mt-0.5">
                    The software never fabricates missing dates or principal balances. Review and supply any missing items below:
                  </p>
                </div>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-2.5">
                {parsedSchedule.missingOrAmbiguousFields!.map(mf => (
                  <div key={mf.key} className="bg-white border border-amber-200 rounded-lg p-2.5 space-y-1">
                    <div className="font-semibold text-slate-900 text-[11px]">{mf.label}</div>
                    <div className="text-[10px] text-amber-800">{mf.message}</div>
                    {onApplyScheduleMetadataCorrections && mf.key !== 'principalSchedule' && (
                      <input
                        type={mf.key === 'originalLoanAmount' || mf.key === 'openingOutstandingPrincipal' || mf.key === 'investmentMade' ? 'number' : 'text'}
                        placeholder={mf.suggestedFix || `Enter ${mf.label}`}
                        value={
                          mf.key === 'disbursementDate'
                            ? missingCorrectionsDraft.disbursementDateRaw ?? ''
                            : mf.key === 'originalLoanAmount'
                            ? missingCorrectionsDraft.originalLoanAmount ?? ''
                            : mf.key === 'openingOutstandingPrincipal'
                            ? missingCorrectionsDraft.openingOutstandingPrincipal ?? ''
                            : mf.key === 'investmentMade'
                            ? missingCorrectionsDraft.rescheduledPrincipal ?? ''
                            : mf.key === 'firstInstallmentDate'
                            ? missingCorrectionsDraft.firstInstallmentDateRaw ?? ''
                            : mf.key === 'expiryDate'
                            ? missingCorrectionsDraft.expiryDateRaw ?? ''
                            : mf.key === 'interval'
                            ? missingCorrectionsDraft.interval ?? ''
                            : ''
                        }
                        onChange={(e) => {
                          const val = e.target.value;
                          setMissingCorrectionsDraft(prev => ({
                            ...prev,
                            ...(mf.key === 'disbursementDate' ? { disbursementDateRaw: val } : {}),
                            ...(mf.key === 'originalLoanAmount' ? { originalLoanAmount: val } : {}),
                            ...(mf.key === 'openingOutstandingPrincipal' ? { openingOutstandingPrincipal: val } : {}),
                            ...(mf.key === 'investmentMade' ? { rescheduledPrincipal: val } : {}),
                            ...(mf.key === 'firstInstallmentDate' ? { firstInstallmentDateRaw: val } : {}),
                            ...(mf.key === 'expiryDate' ? { expiryDateRaw: val } : {}),
                            ...(mf.key === 'interval' ? { interval: val } : {}),
                          }));
                        }}
                        className="w-full bg-slate-50 border border-slate-300 rounded px-2 py-1 text-[11px] font-mono text-slate-900"
                      />
                    )}
                  </div>
                ))}
              </div>
              {onApplyScheduleMetadataCorrections && (
                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={handleApplyDraftCorrections}
                    className="px-3.5 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-semibold text-xs transition-colors"
                  >
                    Apply Verified Schedule Corrections
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Multi-Facility Breakdown Tabs (When Schedule Contains >1 Loan Facility) */}
          {facilities.length > 1 && (
            <div className="p-3.5 bg-indigo-50/55 border border-indigo-200 rounded-xl space-y-2.5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-bold text-indigo-950">
                  Multi-Facility Detection: {facilities.length} Separate Loan Facilities Consolidated
                </span>
                <div className="flex flex-wrap gap-1.5">
                  <button
                    type="button"
                    onClick={() => setSelectedFacilityId('consolidated')}
                    className={`px-2.5 py-1 rounded-md text-[11px] font-semibold border transition-colors ${
                      selectedFacilityId === 'consolidated'
                        ? 'bg-indigo-600 text-white border-indigo-600'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    Consolidated Total
                  </button>
                  {facilities.map(fac => (
                    <button
                      key={fac.facilityId}
                      type="button"
                      onClick={() => setSelectedFacilityId(fac.facilityId)}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-semibold border transition-colors ${
                        selectedFacilityId === fac.facilityId
                          ? 'bg-indigo-600 text-white border-indigo-600'
                          : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                      }`}
                    >
                      {fac.facilityName}
                    </button>
                  ))}
                </div>
              </div>
              <div className="grid grid-cols-1 md:grid-cols-3 gap-2 font-mono text-[11px]">
                {facilities.map(fac => (
                  <div key={`card-${fac.facilityId}`} className="bg-white border border-indigo-200/80 rounded-lg p-2.5 flex flex-col gap-0.5">
                    <div className="font-sans font-bold text-slate-900">{fac.facilityName}</div>
                    <div className="text-slate-600">Opening / Rescheduled: <strong className="text-slate-900">{fmtAmt(fac.openingPrincipal)}</strong></div>
                    <div className="text-rose-700">Principal: <strong>{fmtAmt(fac.grandTotalPrincipal)}</strong> · Profit: <strong className="text-amber-800">{fmtAmt(fac.grandTotalProfit)}</strong></div>
                    <div className="text-slate-500 text-[10px]">Effective FY: {fac.effectiveFinancialYear ?? '-'} · Closing: {fmtAmt(fac.closingBalance)}</div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Validation Errors / Warnings */}
          {(parsedSchedule.validationErrors.length > 0 || parsedSchedule.validationWarnings.length > 0) && (
            <div className="space-y-2 text-xs">
              {parsedSchedule.validationErrors.map((err, idx) => (
                <div key={`err-${idx}`} className="p-3 rounded-xl bg-rose-50 border border-rose-300 text-rose-800 flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0" />
                  <span>{err}</span>
                </div>
              ))}
              {parsedSchedule.validationWarnings.map((warn, idx) => (
                <div key={`warn-${idx}`} className="p-3 rounded-xl bg-amber-50 border border-amber-300 text-amber-900 flex items-center gap-2">
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
                  <span>{warn}</span>
                </div>
              ))}
            </div>
          )}

          {/* AI Period-Wise Repayment Schedule Integration Banner */}
          {(isAIPeriodAnalysisRunning || parsedSchedule.aiPeriodAnalysis || aiPeriodAnalysisError) && (
            <div
              className={`p-3 rounded-xl border text-xs flex flex-wrap items-start justify-between gap-2.5 ${
                isAIPeriodAnalysisRunning
                  ? 'bg-indigo-50/85 border-indigo-200 text-indigo-950'
                  : parsedSchedule.aiPeriodAnalysis && !aiPeriodAnalysisError
                  ? 'bg-emerald-50/80 border-emerald-200 text-emerald-950'
                  : 'bg-amber-50/90 border-amber-300 text-amber-950'
              }`}
            >
              <div className="flex items-start gap-2 min-w-0 flex-1">
                {isAIPeriodAnalysisRunning ? (
                  <Loader2 className="w-4 h-4 text-indigo-600 animate-spin shrink-0 mt-0.5" />
                ) : parsedSchedule.aiPeriodAnalysis && !aiPeriodAnalysisError ? (
                  <Sparkles className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                ) : (
                  <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                )}
                <div className="space-y-0.5">
                  <div className="font-bold flex flex-wrap items-center gap-1.5">
                    <span>
                      {isAIPeriodAnalysisRunning
                        ? 'AI Period-Wise Schedule Analysis Running'
                        : parsedSchedule.aiPeriodAnalysis && !aiPeriodAnalysisError
                        ? 'AI Period-Wise Integration Active (Payment-Date Allocated)'
                        : 'AI Period-Wise Verification Unavailable (Deterministic Period Bucketing Active)'}
                    </span>
                    {parsedSchedule.aiPeriodAnalysis && !isAIPeriodAnalysisRunning && !aiPeriodAnalysisError && (
                      <span className="px-1.5 py-0.5 rounded text-[10px] font-mono bg-white border border-emerald-300 text-emerald-800">
                        {parsedSchedule.aiPeriodAnalysis.modelUsed} · {parsedSchedule.aiPeriodAnalysis.financialYearEnd}
                      </span>
                    )}
                  </div>
                  <p className="text-[11px] opacity-90">
                    {isAIPeriodAnalysisRunning
                      ? aiPeriodAnalysisStatus ||
                        `Allocating installments by actual payment date into ${companyProfile.financialYearEnd} periods...`
                      : parsedSchedule.aiPeriodAnalysis && !aiPeriodAnalysisError
                      ? `${parsedSchedule.aiPeriodAnalysis.methodologySummary} (Inst. Profit → Financial Expenses · Inst. Principal → Repayment of Borrowings & Financing)`
                      : aiPeriodAnalysisError ||
                        'Gemini AI period verification did not complete; exact payment-date totals remain synchronized deterministically.'}
                  </p>
                </div>
              </div>
              {onRetryAIPeriodAnalysis && !isAIPeriodAnalysisRunning && (
                <button
                  type="button"
                  onClick={onRetryAIPeriodAnalysis}
                  className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white hover:bg-slate-50 text-slate-800 border border-slate-300 inline-flex items-center gap-1 shrink-0 transition-colors"
                >
                  <RotateCcw className="w-3 h-3" />
                  {parsedSchedule.aiPeriodAnalysis && !aiPeriodAnalysisError ? 'Re-Verify AI Periods' : 'Retry AI Period Analysis'}
                </button>
              )}
            </div>
          )}

          {/* Year-Wise Extracted Schedule Summary Table */}
          <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
            <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div className="text-xs font-bold text-slate-900">
                {activeFacility
                  ? `${activeFacility.facilityName} — Annual Scheduled Aggregation`
                  : 'Year-Wise Scheduled Aggregation (Exact Principal & Finance Cost Mapping)'}
              </div>
              <button
                type="button"
                onClick={() => setShowInstallmentLedger(!showInstallmentLedger)}
                className="text-xs text-sky-700 hover:text-sky-800 font-semibold inline-flex items-center gap-1"
              >
                {showInstallmentLedger ? <ChevronUp className="w-3.5 h-3.5" /> : <ChevronDown className="w-3.5 h-3.5" />}
                {showInstallmentLedger
                  ? 'Hide 9-Column Uploaded Repayment Ledger'
                  : `Inspect & Edit ${displayedRows.length} Installment Rows (Exact Format)`}
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-xs font-mono">
                <thead className="bg-slate-100 text-slate-700 border-b border-slate-200 text-[11px]">
                  <tr>
                    <th className="py-2.5 px-4 text-left font-sans font-semibold text-slate-900">Financial Year</th>
                    <th className="py-2.5 px-3 text-right font-sans font-semibold">Installments</th>
                    <th className="py-2.5 px-3 text-right font-sans font-semibold text-rose-700">
                      Inst. Principal → Borrowings Repayment
                    </th>
                    <th className="py-2.5 px-3 text-right font-sans font-semibold text-amber-800">
                      Inst. Profit → Finance Cost
                    </th>
                    <th className="py-2.5 px-3 text-right font-sans font-semibold">Total Debt Service</th>
                    <th className="py-2.5 px-3 text-right font-sans font-semibold">Closing Balance</th>
                    <th className="py-2.5 px-4 text-right font-sans font-semibold">Model Horizon Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200/80 tabular-nums">
                  {displayedSummaries.map(row => {
                    const aiPeriodRow = !activeFacility
                      ? parsedSchedule.aiPeriodAnalysis?.periodAllocations.find(p => p.financialYear === row.financialYear)
                      : undefined;
                    return (
                    <tr key={row.financialYear} title={aiPeriodRow?.reasoning} className="hover:bg-slate-50">
                      <td className="py-2 px-4 font-bold text-slate-900">
                        <div>FY {row.financialYear}</div>
                        {row.periodLabel && (
                          <div className="text-[10px] font-normal text-slate-500">{row.periodLabel}</div>
                        )}
                        {aiPeriodRow?.firstPaymentDateISO && aiPeriodRow?.lastPaymentDateISO && (
                          <div className="text-[9px] font-normal text-emerald-700">
                            Payments: {aiPeriodRow.firstPaymentDateISO}..{aiPeriodRow.lastPaymentDateISO}
                          </div>
                        )}
                      </td>
                      <td className="py-2 px-3 text-right text-slate-700">{row.installmentCount}</td>
                      <td className="py-2 px-3 text-right font-bold text-rose-700">
                        {fmtAmt(row.totalPrincipal)}
                      </td>
                      <td className="py-2 px-3 text-right font-bold text-amber-800">
                        {fmtAmt(row.totalProfit)}
                      </td>
                      <td className="py-2 px-3 text-right font-bold text-slate-900">
                        {fmtAmt(row.totalDebtService)}
                      </td>
                      <td className="py-2 px-3 text-right text-slate-700">
                        {fmtAmt(row.closingBalance)}
                      </td>
                      <td className="py-2 px-4 text-right font-sans">
                        {row.isSelectedInModel ? (
                          <span className="text-[10px] font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 px-2 py-0.5 rounded">
                            In Model Horizon
                          </span>
                        ) : (
                          <span className="text-[10px] font-semibold text-sky-800 bg-sky-50 border border-sky-300 px-2 py-0.5 rounded">
                            Will Auto-Include
                          </span>
                        )}
                      </td>
                    </tr>
                    );
                  })}
                  <tr className="bg-emerald-50/75 font-bold text-emerald-800 border-t border-emerald-200">
                    <td className="py-2.5 px-4 font-sans">
                      {activeFacility ? `${activeFacility.facilityName.toUpperCase()} TOTAL` : 'TOTAL SCHEDULE AGGREGATE'}
                    </td>
                    <td className="py-2.5 px-3 text-right">
                      {displayedSummaries.reduce((s, a) => s + a.installmentCount, 0)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-rose-700">
                      {fmtAmt(displayedTotalPrincipal)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-amber-800">
                      {fmtAmt(displayedTotalProfit)}
                    </td>
                    <td className="py-2.5 px-3 text-right text-slate-900">
                      {fmtAmt(displayedTotalDebtService)}
                    </td>
                    <td className="py-2.5 px-3 text-right">{fmtAmt(displayedClosingBalance)}</td>
                    <td className="py-2.5 px-4 text-right font-sans text-[11px]">
                      100% Exact Preservation
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* Expandable Installment-Level Editable Ledger (Exact 9-Column Uploaded Format) */}
          {showInstallmentLedger && (
            <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
                <span className="font-semibold text-slate-900">
                  Repayment Schedule (Exact 9-Column Uploaded Format{activeFacility ? ` · ${activeFacility.facilityName}` : ''})
                </span>
                <span className="text-[11px] text-slate-600">
                  Editing any installment auto-recalculates running Balance, row Total, and fiscal totals
                </span>
              </div>
              <div className="max-h-80 overflow-y-auto overflow-x-auto">
                <table className="w-full text-xs font-mono">
                  <thead className="bg-slate-100 sticky top-0 text-slate-700 border-b border-slate-200 text-[10px]">
                    <tr>
                      <th className="py-2 px-3 text-left font-sans font-semibold">Event Type.</th>
                      <th className="py-2 px-2 text-left font-sans font-semibold">EMI Date</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Inst. Principal</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Inst. Profit</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Gestation Payment</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Over due Gest.</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Overdue Profit</th>
                      <th className="py-2 px-2 text-right font-sans font-semibold">Balance</th>
                      <th className="py-2 px-3 text-right font-sans font-semibold">Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200/70 tabular-nums">
                    {displayedRows.map(r => (
                      <tr
                        key={r.id}
                        className={
                          r.isPreEffectiveDate && !parsedSchedule.includePreEffectiveRows
                            ? 'bg-amber-50/40 text-slate-400 line-through'
                            : r.isDisbursement
                            ? 'bg-sky-50/70 text-sky-900'
                            : 'hover:bg-slate-50'
                        }
                      >
                        <td className="py-1.5 px-3 font-sans text-slate-800 whitespace-nowrap">
                          {r.eventType}
                          <span className="ml-1.5 text-[9px] text-slate-400">FY{r.financialYear}</span>
                        </td>
                        <td className="py-1.5 px-2">
                          <input
                            type="text"
                            value={r.emiDateRaw}
                            onChange={(e) => handleUpdateInstallmentCell(r.id, 'emiDateRaw', e.target.value)}
                            className="w-24 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-xs text-slate-900 focus:outline-none focus:border-emerald-600"
                          />
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          {r.isDisbursement ? '0.00' : (
                            <input
                              type="number"
                              step="0.01"
                              value={r.instPrincipal}
                              onChange={(e) => handleUpdateInstallmentCell(r.id, 'instPrincipal', e.target.value)}
                              className="w-24 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-right text-xs text-rose-700 font-semibold focus:outline-none focus:border-emerald-600"
                            />
                          )}
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          {r.isDisbursement ? '0.00' : (
                            <input
                              type="number"
                              step="0.01"
                              value={r.instProfit}
                              onChange={(e) => handleUpdateInstallmentCell(r.id, 'instProfit', e.target.value)}
                              className="w-24 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-right text-xs text-amber-800 font-semibold focus:outline-none focus:border-emerald-600"
                            />
                          )}
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          {r.isDisbursement ? '0.00' : (
                            <input
                              type="number"
                              step="0.01"
                              value={r.gestationPayment || 0}
                              onChange={(e) => handleUpdateInstallmentCell(r.id, 'gestationPayment', e.target.value)}
                              className="w-20 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-right text-xs text-slate-700 focus:outline-none focus:border-emerald-600"
                            />
                          )}
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          {r.isDisbursement ? '0.00' : (
                            <input
                              type="number"
                              step="0.01"
                              value={r.overdueGestation || 0}
                              onChange={(e) => handleUpdateInstallmentCell(r.id, 'overdueGestation', e.target.value)}
                              className="w-20 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-right text-xs text-slate-700 focus:outline-none focus:border-emerald-600"
                            />
                          )}
                        </td>
                        <td className="py-1.5 px-2 text-right">
                          {r.isDisbursement ? '0.00' : (
                            <input
                              type="number"
                              step="0.01"
                              value={r.overdueProfit || 0}
                              onChange={(e) => handleUpdateInstallmentCell(r.id, 'overdueProfit', e.target.value)}
                              className="w-20 bg-white border border-slate-300 rounded px-1.5 py-0.5 text-right text-xs text-slate-700 focus:outline-none focus:border-emerald-600"
                            />
                          )}
                        </td>
                        <td className="py-1.5 px-2 text-right text-slate-600">{fmtAmt(r.balance)}</td>
                        <td className="py-1.5 px-3 text-right text-slate-900 font-medium">{fmtAmt(r.totalInstallment)}</td>
                      </tr>
                    ))}
                    <tr className="bg-emerald-50/85 font-bold text-slate-900 border-t-2 border-emerald-300">
                      <td className="py-2 px-3 font-sans">Total :</td>
                      <td className="py-2 px-2"></td>
                      <td className="py-2 px-2 text-right text-rose-700">{fmtAmt(parsedSchedule.grandTotalPrincipal)}</td>
                      <td className="py-2 px-2 text-right text-amber-800">{fmtAmt(parsedSchedule.grandTotalProfit)}</td>
                      <td className="py-2 px-2 text-right">{fmtAmt(parsedSchedule.grandTotalGestationPayment ?? 0)}</td>
                      <td className="py-2 px-2 text-right">{fmtAmt(parsedSchedule.grandTotalOverdueGestation ?? 0)}</td>
                      <td className="py-2 px-2 text-right">{fmtAmt(parsedSchedule.grandTotalOverdueProfit ?? 0)}</td>
                      <td className="py-2 px-2 text-right">{fmtAmt(parsedSchedule.closingBalance ?? 0)}</td>
                      <td className="py-2 px-3 text-right">{fmtAmt(parsedSchedule.grandTotalDebtService)}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
              <div className="px-4 py-2 bg-slate-50 border-t border-slate-200 text-[10px] text-slate-500 font-sans">
                {parsedSchedule.metadata.preparedByNote ||
                  `Data Source: ${parsedSchedule.metadata.sourceFileName} (${parsedSchedule.metadata.parserMethod})`}
              </div>
            </div>
          )}

          {/* Implementation Controls & Primary CTA */}
          <div className="p-4 bg-emerald-50/60 border border-emerald-200 rounded-xl flex flex-col lg:flex-row lg:items-center justify-between gap-4">
            <div className="flex flex-wrap items-center gap-4 text-xs text-slate-700">
              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={autoIncludeScheduleYears}
                  onChange={(e) => updateImplOption({ autoIncludeScheduleYears: e.target.checked })}
                  className="rounded border-slate-300 bg-white text-emerald-600 focus:ring-emerald-500"
                />
                <span>Auto-include all schedule years in selected horizon</span>
              </label>

              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={alignHistoricalScale}
                  onChange={(e) => updateImplOption({ alignHistoricalScale: e.target.checked })}
                  className="rounded border-slate-300 bg-white text-emerald-600 focus:ring-emerald-500"
                />
                <span>Proportionately align business scale if capacity lift &gt; 1.5x</span>
              </label>

              <label
                className="inline-flex items-center gap-2 cursor-pointer"
                title="When enabled, recalculates custom historical Long-Term Loan and Finance Cost to align directly to this schedule's Disbursement Date and applicable interest rate."
              >
                <input
                  type="checkbox"
                  checked={alignCustomHistoricalToSchedule}
                  onChange={(e) => updateImplOption({ alignCustomHistoricalToSchedule: e.target.checked })}
                  className="rounded border-slate-300 bg-white text-emerald-600 focus:ring-emerald-500"
                />
                <span>Align existing historical Loan &amp; Finance Cost to Disbursement Date timeline</span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2.5 shrink-0">
              <button
                type="button"
                disabled={!parsedSchedule.isValid || isAILoanAdjustmentRunning}
                onClick={() =>
                  onImplementRepaymentSchedule({
                    autoIncludeScheduleYears,
                    alignHistoricalScale,
                    alignCustomHistoricalToSchedule,
                  })
                }
                className="px-5 py-2.5 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white shadow-sm transition-all flex items-center justify-center gap-2 shrink-0"
              >
                <Play className="w-4 h-4 fill-white" />
                Implement Repayment Schedule
              </button>

              {onImplementAILoanAdjustment && (
                <button
                  type="button"
                  disabled={!parsedSchedule.isValid || isAILoanAdjustmentRunning}
                  onClick={() =>
                    void onImplementAILoanAdjustment({
                      autoIncludeScheduleYears,
                      alignHistoricalScale,
                    })
                  }
                  title="Use AI to calculate year-wise Long-Term Loan balances & Finance Cost from the Repayment Schedule disbursement date to each reporting date across all previous and projected financial statements, settling Long-Term Loan to NIL in the final projected year."
                  className="px-5 py-2.5 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white shadow-sm transition-all flex items-center justify-center gap-2 shrink-0"
                >
                  {isAILoanAdjustmentRunning ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : (
                    <Wand2 className="w-4 h-4" />
                  )}
                  {isAILoanAdjustmentRunning
                    ? 'Calculating AI Loan Adjustment...'
                    : 'Implement AI-Based Loan Adjustment'}
                </button>
              )}
            </div>
          </div>

          {isAILoanAdjustmentRunning && (
            <div className="p-3.5 rounded-xl bg-indigo-50 border border-indigo-200 text-xs text-indigo-950 flex items-center gap-3 shadow-sm">
              <Loader2 className="w-4 h-4 text-indigo-600 animate-spin shrink-0" />
              <div>
                <div className="font-bold">Processing AI-Based Loan Adjustment</div>
                <p className="mt-0.5 text-indigo-800">
                  {aiLoanAdjustmentStatus || 'Calculating period-adjusted Long-Term Loan balances & Finance Cost...'}
                </p>
              </div>
            </div>
          )}

          {aiLoanAdjustmentError && (
            <div className="p-3.5 rounded-xl bg-rose-50 border border-rose-300 text-xs text-rose-900 flex flex-wrap items-start justify-between gap-3">
              <div className="flex items-start gap-2 min-w-0 flex-1">
                <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold">AI-Based Loan Adjustment Temporarily Interrupted</div>
                  <p className="mt-0.5 text-rose-800">{aiLoanAdjustmentError}</p>
                  <p className="mt-1 text-[11px] text-rose-700 font-medium">
                    All uploaded schedule files, inputs, and previous financial statement figures remain safely preserved.
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {onImplementAILoanAdjustment && (
                  <button
                    type="button"
                    disabled={!parsedSchedule.isValid || isAILoanAdjustmentRunning}
                    onClick={() =>
                      void onImplementAILoanAdjustment({
                        autoIncludeScheduleYears,
                        alignHistoricalScale,
                      })
                    }
                    className="px-3 py-1.5 rounded-lg text-[11px] font-bold bg-rose-700 hover:bg-rose-600 disabled:opacity-50 text-white shadow-sm flex items-center gap-1.5"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Retry AI Adjustment
                  </button>
                )}
                {onDismissAILoanAdjustmentError && (
                  <button
                    type="button"
                    onClick={onDismissAILoanAdjustmentError}
                    aria-label="Dismiss AI loan adjustment error"
                    className="text-rose-700 hover:text-rose-900 p-1 rounded"
                  >
                    <X className="w-4 h-4" />
                  </button>
                )}
              </div>
            </div>
          )}

          {!isAILoanAdjustmentRunning && !aiLoanAdjustmentError && aiLoanAdjustmentSuccess && (
            <div className="p-3.5 rounded-xl bg-emerald-50 border border-emerald-300 text-xs text-emerald-950 flex items-start justify-between gap-3">
              <div className="flex items-start gap-2">
                <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
                <div>
                  <div className="font-bold">AI-Based Loan Adjustment Applied &amp; Verified</div>
                  <p className="mt-0.5 text-emerald-900">{aiLoanAdjustmentSuccess}</p>
                </div>
              </div>
              {onDismissAILoanAdjustmentSuccess && (
                <button
                  type="button"
                  onClick={onDismissAILoanAdjustmentSuccess}
                  aria-label="Dismiss AI loan adjustment confirmation"
                  className="text-emerald-700 hover:text-emerald-950 p-1 rounded shrink-0"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>
          )}

          {aiLoanAdjustmentResult && (
            <div className="bg-indigo-50/60 border border-indigo-200 rounded-xl overflow-hidden text-xs">
              <div className="px-4 py-3 bg-indigo-50 border-b border-indigo-200 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <Sparkles className="w-4 h-4 text-indigo-600" />
                  <span className="font-bold text-slate-900">
                    AI-Based Loan Adjustment Applied Across Previous &amp; Projected Financial Statements
                  </span>
                  <span className={`text-[10px] font-bold px-2 py-0.5 rounded border ${
                    aiLoanAdjustmentResult.isFinalProjectedYearNil
                      ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                      : 'bg-amber-50 text-amber-800 border-amber-300'
                  }`}>
                    {aiLoanAdjustmentResult.isFinalProjectedYearNil ? 'Final Year LT Loan: NIL (0)' : 'Terminal Balance Active'}
                  </span>
                  {aiLoanAdjustmentResult.deterministicVerified && (
                    <span className="text-[10px] font-bold px-2 py-0.5 rounded border bg-white text-indigo-800 border-indigo-200">
                      IFRS 9 Verified · {aiLoanAdjustmentResult.modelUsed}
                      {aiLoanAdjustmentResult.fallbackUsed ? ' (Backup Fallback)' : ''}
                    </span>
                  )}
                </div>
                <button
                  type="button"
                  onClick={() => setShowAILoanPanel(!showAILoanPanel)}
                  className="text-[11px] font-semibold text-indigo-700 hover:text-indigo-900 flex items-center gap-1"
                >
                  {showAILoanPanel ? (
                    <>
                      Hide AI Breakdown <ChevronUp className="w-3.5 h-3.5" />
                    </>
                  ) : (
                    <>
                      Show AI Breakdown ({aiLoanAdjustmentResult.years.length} Years) <ChevronDown className="w-3.5 h-3.5" />
                    </>
                  )}
                </button>
              </div>

              {showAILoanPanel && (
                <div className="p-4 space-y-3">
                  <p className="text-[11px] text-slate-700 leading-relaxed">
                    {aiLoanAdjustmentResult.methodologySummary}
                  </p>
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 text-[11px] font-mono">
                    <div className="bg-white border border-indigo-200/80 rounded-lg p-2">
                      <span className="font-sans text-[10px] text-slate-500 block">Investment / Rescheduled</span>
                      <strong className="text-slate-900">{fmtAmt(aiLoanAdjustmentResult.investmentAmount)}</strong>
                    </div>
                    <div className="bg-white border border-indigo-200/80 rounded-lg p-2">
                      <span className="font-sans text-[10px] text-slate-500 block">Disbursement Date</span>
                      <strong className="text-slate-900">{aiLoanAdjustmentResult.disbursementDateISO || 'Schedule-Linked'}</strong>
                    </div>
                    <div className="bg-white border border-indigo-200/80 rounded-lg p-2">
                      <span className="font-sans text-[10px] text-slate-500 block">Applicable Interest Rate</span>
                      <strong className="text-indigo-800">{aiLoanAdjustmentResult.applicableInterestRatePct.toFixed(2)}% p.a.</strong>
                    </div>
                    <div className="bg-white border border-indigo-200/80 rounded-lg p-2">
                      <span className="font-sans text-[10px] text-slate-500 block">Reporting Year-End</span>
                      <strong className="text-slate-900">{aiLoanAdjustmentResult.reportingYearEnd}</strong>
                    </div>
                  </div>

                  <div className="bg-white border border-indigo-200/80 rounded-lg overflow-x-auto">
                    <table className="w-full text-[11px] font-mono">
                      <thead className="bg-slate-100 text-slate-700 border-b border-slate-200">
                        <tr>
                          <th className="py-2 px-2.5 text-left font-sans font-semibold">FY</th>
                          <th className="py-2 px-2.5 text-left font-sans font-semibold">Period</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold">Days</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold">Opening Loan</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold">Disb. Adj.</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold">Period Int.</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold text-rose-700">Principal Repaid</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold text-indigo-800">BS Long-Term Loan</th>
                          <th className="py-2 px-2.5 text-right font-sans font-semibold text-amber-800">IS Finance Cost</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200/70 tabular-nums">
                        {aiLoanAdjustmentResult.years.map(ay => (
                          <tr key={ay.year} title={ay.reasoning} className="hover:bg-indigo-50/40">
                            <td className="py-1.5 px-2.5 font-bold text-slate-900 whitespace-nowrap">
                              {ay.year} {ay.isProjected ? '(P)' : '(H)'}
                            </td>
                            <td className="py-1.5 px-2.5 text-slate-600 whitespace-nowrap">
                              {ay.periodStartISO} → {ay.periodEndISO}
                            </td>
                            <td className="py-1.5 px-2.5 text-right text-slate-600">{ay.activeDays}/{ay.fyTotalDays}</td>
                            <td className="py-1.5 px-2.5 text-right">{fmtAmt(ay.openingLongTermLoan)}</td>
                            <td className="py-1.5 px-2.5 text-right">{fmtAmt(ay.disbursementAdjustment)}</td>
                            <td className="py-1.5 px-2.5 text-right">{fmtAmt(ay.periodInterestAccrued)}</td>
                            <td className="py-1.5 px-2.5 text-right text-rose-700">{fmtAmt(ay.scheduledPrincipalRepayment)}</td>
                            <td className="py-1.5 px-2.5 text-right font-bold text-indigo-900">{fmtAmt(ay.closingLongTermLoan)}</td>
                            <td className="py-1.5 px-2.5 text-right font-semibold text-amber-800">{fmtAmt(ay.financeCostAdjustment)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Rescheduling Date Balance Reconciliation, Continuous BS Roll-Forward & 16-Item Pre-Output Checklist */}
          {loanIntegrationReport && (
            <div className="space-y-4">
              {/* Reconciliation Card */}
              <div className={`p-4 rounded-xl border text-xs space-y-3 ${
                loanIntegrationReport.reconciliation.hasDiscrepancy
                  ? 'bg-amber-50/85 border-amber-300'
                  : 'bg-slate-50/95 border-slate-200'
              }`}>
                <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 pb-2">
                  <div className="font-bold text-slate-900 flex items-center gap-2">
                    <span>Rescheduling Date Balance Reconciliation</span>
                    {loanIntegrationReport.reconciliation.hasDiscrepancy ? (
                      <span className="px-2 py-0.5 rounded bg-amber-100 text-amber-900 border border-amber-300 text-[10px]">
                        Discrepancy Detected — Manual Verification Required
                      </span>
                    ) : (
                      <span className="px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-300 text-[10px]">
                        Reconciled (No Duplicate Borrowing)
                      </span>
                    )}
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setShowRollForwardPanel(!showRollForwardPanel)}
                      className="text-[11px] font-semibold text-sky-700 hover:text-sky-900"
                    >
                      {showRollForwardPanel ? 'Hide Loan Roll-Forward' : 'Show Loan Roll-Forward'}
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowChecklistPanel(!showChecklistPanel)}
                      className="text-[11px] font-semibold text-emerald-700 hover:text-emerald-900"
                    >
                      {showChecklistPanel ? 'Hide 16-Item Checklist' : `16-Item Checklist (${loanIntegrationReport.checklist.filter(c => c.passed).length}/16 Passed)`}
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5 font-mono text-[11px]">
                  <div className="bg-white border border-slate-200 rounded-lg p-2.5">
                    <div className="font-sans text-[10px] text-slate-500">Historical Opening Loan</div>
                    <div className="font-bold text-slate-900">{fmtAmt(loanIntegrationReport.reconciliation.openingPrincipalBeforeRescheduling)}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded-lg p-2.5">
                    <div className="font-sans text-[10px] text-slate-500">Calc. Pre-Resched. Balance</div>
                    <div className="font-bold text-slate-900">{fmtAmt(loanIntegrationReport.reconciliation.calculatedOutstandingPrincipal)}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded-lg p-2.5">
                    <div className="font-sans text-[10px] text-slate-500">Schedule Rescheduled Principal</div>
                    <div className="font-bold text-sky-800">{fmtAmt(loanIntegrationReport.reconciliation.scheduleRescheduledPrincipal)}</div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded-lg p-2.5">
                    <div className="font-sans text-[10px] text-slate-500">Reconciliation Difference</div>
                    <div className={`font-bold ${Math.abs(loanIntegrationReport.reconciliation.difference) > 1 ? 'text-amber-800' : 'text-emerald-700'}`}>
                      {fmtAmt(loanIntegrationReport.reconciliation.difference)}
                    </div>
                  </div>
                  <div className="bg-white border border-slate-200 rounded-lg p-2.5">
                    <div className="font-sans text-[10px] text-slate-500">
                      Pre-Resched. Rate / Accrued Int.
                    </div>
                    <div className="font-bold text-amber-800">
                      {(loanIntegrationReport.reconciliation.applicableInterestRatePct ?? defaultInterestRatePct).toFixed(2)}%
                      {loanIntegrationReport.reconciliation.isMidYearEffective && (
                        <span className="block text-[10px] font-normal text-slate-600">
                          {loanIntegrationReport.reconciliation.preEffectiveDays}d: {fmtAmt(loanIntegrationReport.reconciliation.preReschedulingAccruedInterest ?? 0)}
                        </span>
                      )}
                    </div>
                  </div>
                  {onUpdateLoanVerificationOverrides && (
                    <div className="bg-white border border-slate-200 rounded-lg p-2.5 space-y-1">
                      <label className="font-sans text-[10px] text-slate-600 font-semibold block">Verified Opening Override</label>
                      <input
                        type="number"
                        step="0.01"
                        placeholder={String(loanIntegrationReport.reconciliation.scheduleRescheduledPrincipal)}
                        value={loanVerificationOverrides.verifiedRescheduledPrincipalOverride ?? ''}
                        onChange={(e) => {
                          const raw = e.target.value;
                          onUpdateLoanVerificationOverrides({
                            ...loanVerificationOverrides,
                            verifiedRescheduledPrincipalOverride: raw === '' ? undefined : Math.max(0, Number(raw) || 0),
                          });
                        }}
                        className="w-full bg-slate-50 border border-slate-300 rounded px-1.5 py-0.5 text-[11px] font-mono text-slate-900"
                      />
                      <label className="font-sans text-[10px] text-slate-600 font-semibold block">Rate Override (% p.a.)</label>
                      <input
                        type="number"
                        step="0.01"
                        min="0"
                        max="45"
                        placeholder={String(loanIntegrationReport.reconciliation.applicableInterestRatePct ?? defaultInterestRatePct)}
                        value={loanVerificationOverrides.applicableInterestRatePct ?? ''}
                        onChange={(e) => {
                          const raw = e.target.value;
                          onUpdateLoanVerificationOverrides({
                            ...loanVerificationOverrides,
                            applicableInterestRatePct: raw === '' ? undefined : Math.max(0, Math.min(45, Number(raw) || 0)),
                          });
                        }}
                        className="w-full bg-slate-50 border border-slate-300 rounded px-1.5 py-0.5 text-[11px] font-mono text-slate-900"
                      />
                    </div>
                  )}
                </div>

                {/* Final Zero-Balance Validation Banner */}
                <div className={`p-2.5 rounded-lg border text-[11px] flex flex-wrap items-center justify-between gap-2 ${
                  loanIntegrationReport.finalZeroBalance.isZeroBalanced
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                    : 'bg-amber-50 border-amber-300 text-amber-950'
                }`}>
                  <div>
                    <strong>Final Zero-Balance Validation ({loanIntegrationReport.finalZeroBalance.status}): </strong>
                    Verified Principal {fmtAmt(loanIntegrationReport.finalZeroBalance.verifiedOpeningRescheduledPrincipal)} + Authorized Additions{' '}
                    {fmtAmt(loanIntegrationReport.finalZeroBalance.authorizedPostEffectiveBorrowings)} - Cumulative Principal Repaid{' '}
                    {fmtAmt(loanIntegrationReport.finalZeroBalance.cumulativeScheduledPrincipalRepaid)} = Final BS Closing{' '}
                    <strong className="font-mono">{fmtAmt(loanIntegrationReport.finalZeroBalance.actualFinalProjectedClosingLoan)}</strong>
                    {loanIntegrationReport.finalZeroBalance.discrepancyExplanation && (
                      <span className="ml-1.5">({loanIntegrationReport.finalZeroBalance.discrepancyExplanation})</span>
                    )}
                  </div>
                </div>
              </div>

              {/* Continuous Long-Term Loan Roll-Forward Table */}
              {showRollForwardPanel && loanIntegrationReport.rollForwardYears.length > 0 && (() => {
                const hasAnyCap = loanIntegrationReport.rollForwardYears.some(r => (r.capitalizedInterest ?? 0) > 0.01);
                return (
                <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
                  <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-xs">
                    <span className="font-bold text-slate-900">
                      Continuous Long-Term Loan Roll-Forward Ledger (Note 7.00 &amp; Balance Sheet Continuity)
                    </span>
                    <span className="text-[11px] text-slate-600 font-mono">
                      {hasAnyCap
                        ? 'Closing = Opening + Disbursements/Additions + Capitalized Int. - Repayments'
                        : 'Closing = Opening + Authorized Additions - Repayments'}
                    </span>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-[11px] font-mono">
                      <thead className="bg-slate-100 text-slate-700 border-b border-slate-200">
                        <tr>
                          <th className="py-2 px-3 text-left font-sans font-semibold">FY</th>
                          <th className="py-2 px-3 text-right font-sans font-semibold">Opening Loan</th>
                          <th className="py-2 px-3 text-right font-sans font-semibold">Additions</th>
                          {hasAnyCap && (
                            <th className="py-2 px-3 text-right font-sans font-semibold text-indigo-700">Cap. Interest</th>
                          )}
                          <th className="py-2 px-3 text-right font-sans font-semibold text-rose-700">Principal Repaid</th>
                          <th className="py-2 px-3 text-right font-sans font-semibold">Closing Loan</th>
                          <th className="py-2 px-3 text-right font-sans font-semibold">BS Closing</th>
                          <th className="py-2 px-3 text-right font-sans font-semibold text-amber-800">Finance Cost</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200/70 tabular-nums">
                        {loanIntegrationReport.rollForwardYears.map(rf => (
                          <tr key={rf.year} className={rf.isReschedulingEffectiveYear ? 'bg-sky-50/55' : 'hover:bg-slate-50'}>
                            <td className="py-1.5 px-3 font-bold text-slate-900 whitespace-nowrap">
                              {rf.year} {rf.isProjected ? '(P)' : '(H)'}
                              {rf.isReschedulingEffectiveYear && (
                                <span className="ml-1 text-[9px] font-sans font-bold text-sky-700">· Eff.</span>
                              )}
                            </td>
                            <td className="py-1.5 px-3 text-right">{fmtAmt(rf.openingLongTermLoan)}</td>
                            <td className="py-1.5 px-3 text-right">{fmtAmt(rf.additionalBorrowings)}</td>
                            {hasAnyCap && (
                              <td className="py-1.5 px-3 text-right text-indigo-700">{fmtAmt(rf.capitalizedInterest ?? 0)}</td>
                            )}
                            <td className="py-1.5 px-3 text-right text-rose-700">{fmtAmt(rf.principalRepayment)}</td>
                            <td className="py-1.5 px-3 text-right font-semibold">{fmtAmt(rf.closingLongTermLoan)}</td>
                            <td className={`py-1.5 px-3 text-right font-bold ${
                              Math.abs(rf.closingLongTermLoan - rf.statementClosingLongTermLoan) > 0.5 ? 'text-rose-700' : 'text-emerald-700'
                            }`}>
                              {fmtAmt(rf.statementClosingLongTermLoan)}
                            </td>
                            <td className="py-1.5 px-3 text-right text-amber-800">{fmtAmt(rf.financeCost)}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
                );
              })()}

              {/* 16-Item Mandatory Pre-Output Validation Checklist */}
              {showChecklistPanel && (
                <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-2.5 text-xs">
                  <div className="flex items-center justify-between border-b border-slate-200 pb-2">
                    <span className="font-bold text-slate-900">16-Item Mandatory Pre-Output Validation Checklist</span>
                    <span className="text-[11px] font-mono text-slate-600">
                      Pass: {loanIntegrationReport.checklist.filter(c => c.severity === 'pass').length} · Warning: {loanIntegrationReport.warningCount} · Fail: {loanIntegrationReport.failCount}
                    </span>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                    {loanIntegrationReport.checklist.map(item => (
                      <div
                        key={item.code}
                        className={`p-2 rounded-lg border text-[11px] flex items-start gap-2 ${
                          item.severity === 'pass'
                            ? 'bg-emerald-50/50 border-emerald-200 text-emerald-950'
                            : item.severity === 'warning'
                            ? 'bg-amber-50/70 border-amber-200 text-amber-950'
                            : 'bg-rose-50/80 border-rose-300 text-rose-950'
                        }`}
                      >
                        <span className="font-mono font-bold shrink-0">{item.code}</span>
                        <div>
                          <div className="font-semibold">{item.label}</div>
                          <div className="text-[10px] opacity-85">{item.detail}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* Implementation Summary Feedback */}
      {isScheduleImplemented && lastImplementationResult && (
        <div className="p-4 rounded-xl bg-emerald-50 border border-emerald-300 text-xs text-emerald-900 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-start gap-2.5">
            <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
            <div>
              <div className="font-bold text-slate-900">
                Repayment Schedule Successfully Implemented &amp; Financial Statements Optimized
              </div>
              <p className="text-emerald-800 mt-0.5">
                Locked exact annual Principal &amp; Finance Cost across years{' '}
                <strong className="font-mono">{lastImplementationResult.coveredYears.join(', ')}</strong>. Minimum achieved{' '}
                <strong className="font-mono">EBITDA DSCR: {lastImplementationResult.minEbitdaDscr}x</strong> ·{' '}
                <strong className="font-mono">Cash DSCR: {lastImplementationResult.minCashDscr}x</strong>
                {lastImplementationResult.scaleFactorApplied > 1.02 && (
                  <span> · Operating scale calibrated by {lastImplementationResult.scaleFactorApplied.toFixed(2)}x for sustainable repayment coverage</span>
                )}.
              </p>
            </div>
          </div>
        </div>
      )}

      {/* Debt Servicing & Repayment Capacity Analysis (DSCR) Matrix */}
      {debtServiceCoverage.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-xs">
          <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <ShieldCheck className="w-4 h-4 text-emerald-600" />
              <span className="text-xs font-bold text-slate-900">
                Debt Servicing &amp; Repayment Capacity Analysis (DSCR)
              </span>
              {isScheduleImplemented && (
                <span className="text-[10px] font-semibold text-emerald-800 bg-emerald-50 border border-emerald-300 px-2 py-0.5 rounded inline-flex items-center gap-1">
                  <Sparkles className="w-3 h-3" />
                  Schedule-Optimized
                </span>
              )}
            </div>
            <span className="text-[11px] text-slate-600 font-mono">
              Target Sustainability Threshold: EBITDA DSCR ≥ 1.25x · Positive Closing Cash
            </span>
          </div>

          {minHistDscr !== null && minProjDscr !== null && minHistDscr < 1.0 && minProjDscr >= 1.25 && (
            <div className="px-4 py-2.5 bg-gradient-to-r from-rose-50/80 via-slate-50 to-emerald-50/80 border-b border-slate-200 grid grid-cols-1 md:grid-cols-2 gap-3 text-[11px]">
              <div className="text-rose-900">
                <strong className="font-bold">Historical Pre-Rescheduling Inability:</strong>{' '}
                Compressed margins and heavy legacy debt obligations constrained Historical EBITDA DSCR to{' '}
                <span className="font-mono font-bold">{minHistDscr.toFixed(2)}x (&lt; 1.00x)</span>, substantiating rescheduling necessity.
              </div>
              <div className="text-emerald-900">
                <strong className="font-bold">Projected Post-Rescheduling Capacity:</strong>{' '}
                Restructured tenor &amp; stabilized operating margins lift Projected EBITDA DSCR to{' '}
                <span className="font-mono font-bold">≥ {minProjDscr.toFixed(2)}x</span> with positive liquidity across the repayment horizon.
              </div>
            </div>
          )}

          <div className="overflow-x-auto">
            <table className="w-full text-xs font-mono">
              <thead className="bg-slate-100 text-slate-700 border-b border-slate-200 text-[11px]">
                <tr>
                  <th className="py-2.5 px-3 text-left font-sans font-semibold text-slate-900">Year</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">EBITDA</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">Pre-Fin OCF</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold text-rose-700">Principal</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold text-amber-800">Finance Cost</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">Debt Service</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">EBITDA DSCR</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">Cash DSCR</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">Closing Cash</th>
                  <th className="py-2.5 px-3 text-right font-sans font-semibold">Capacity</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200/70 tabular-nums">
                {debtServiceCoverage.map(row => (
                  <tr
                    key={row.year}
                    title={row.reschedulingContext || ''}
                    className={row.isScheduleCovered ? 'bg-emerald-50/45 hover:bg-emerald-50/80' : 'hover:bg-slate-50'}
                  >
                    <td className="py-2 px-3 font-bold text-slate-900 whitespace-nowrap">
                      {row.year}{' '}
                      <span className="text-[9px] font-sans font-normal text-slate-500">
                        {row.isProjected ? '(P)' : '(H)'}
                      </span>
                      {row.isScheduleCovered && (
                        <Lock className="w-2.5 h-2.5 text-emerald-600 inline ml-1" />
                      )}
                    </td>
                    <td className="py-2 px-3 text-right text-slate-800">{fmtAmt(row.ebitda)}</td>
                    <td className="py-2 px-3 text-right text-slate-800">{fmtAmt(row.operatingCashFlowBeforeFinance)}</td>
                    <td className="py-2 px-3 text-right text-rose-700 font-medium">{fmtAmt(row.scheduledPrincipal)}</td>
                    <td className="py-2 px-3 text-right text-amber-800 font-medium">{fmtAmt(row.scheduledFinanceCost)}</td>
                    <td className="py-2 px-3 text-right font-bold text-slate-900">{fmtAmt(row.totalDebtService)}</td>
                    <td className={`py-2 px-3 text-right font-bold ${
                      row.ebitdaDscr >= 1.25 ? 'text-emerald-700' : row.ebitdaDscr >= 1.0 ? 'text-amber-800' : 'text-rose-700'
                    }`}>
                      {row.ebitdaDscr.toFixed(2)}x
                    </td>
                    <td className={`py-2 px-3 text-right font-bold ${
                      row.cashDscr >= 1.15 ? 'text-emerald-700' : row.cashDscr >= 1.0 ? 'text-amber-800' : 'text-rose-700'
                    }`}>
                      {row.cashDscr.toFixed(2)}x
                    </td>
                    <td className={`py-2 px-3 text-right font-semibold ${
                      row.closingCash >= 0 ? 'text-emerald-700' : 'text-rose-700'
                    }`}>
                      {fmtAmt(row.closingCash)}
                    </td>
                    <td className="py-2 px-3 text-right font-sans">
                      <span
                        title={row.reschedulingContext || ''}
                        className={`text-[10px] font-bold px-2 py-0.5 rounded border ${
                          row.capacityStatus === 'STRONG'
                            ? 'text-emerald-800 bg-emerald-50 border-emerald-300'
                            : row.capacityStatus === 'ADEQUATE'
                            ? 'text-sky-800 bg-sky-50 border-sky-300'
                            : row.capacityStatus === 'TIGHT'
                            ? 'text-amber-900 bg-amber-50 border-amber-300'
                            : 'text-rose-800 bg-rose-50 border-rose-300'
                        }`}
                      >
                        {row.capacityStatus}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
