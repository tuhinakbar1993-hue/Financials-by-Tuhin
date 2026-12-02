import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Building2,
  Calendar,
  CheckCircle2,
  FileSpreadsheet,
  Loader2,
  RotateCcw,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import {
  CompanyProfile,
  ExcelUploadSnapshot,
  ProjectionAssumptions,
  UploadedExcelExtractedYear,
  UploadedExcelParsedWorkbook,
} from '../types/financial';
import {
  ExcelPeriodSyncMode,
  MetadataApplyFlags,
  YearSelectionDecision,
  parseFinancialStatementsExcelViaAI,
} from '../services/excelStatementImporter';
import { YearSelectorControl } from './YearSelectorControl';

interface ExcelStatementsUploadStudioProps {
  companyProfile: CompanyProfile;
  assumptions: ProjectionAssumptions;
  parsedWorkbook: UploadedExcelParsedWorkbook | null;
  onSetParsedWorkbook: (workbook: UploadedExcelParsedWorkbook | null) => void;
  excelUploadSnapshot: ExcelUploadSnapshot | null;
  isExcelStatementsApplied: boolean;
  onApplyUploadedWorkbook: (params: {
    parsedWorkbook: UploadedExcelParsedWorkbook;
    yearSelections: YearSelectionDecision[];
    periodSyncMode: ExcelPeriodSyncMode;
    metadataFlags: MetadataApplyFlags;
  }) => Promise<void> | void;
  onRevertExcelSnapshot: () => void;
  onOpenCompanyModal: () => void;
  onGoToStatements: () => void;
  selectedHistoricalYears?: number[];
  selectedProjectedYears?: number[];
  onToggleHistoricalYear?: (year: number) => void;
  onToggleProjectedYear?: (year: number) => void;
  onSetHistoricalYears?: (years: number[]) => void;
  onSetProjectedYears?: (years: number[]) => void;
}

function fmtExact(val: number | undefined): string {
  if (val === undefined || val === null || !Number.isFinite(val)) return '—';
  const absVal = Math.abs(val);
  const hasDecimals = Math.abs(absVal - Math.round(absVal)) >= 0.005;
  const formatted = absVal.toLocaleString('en-US', {
    minimumFractionDigits: hasDecimals ? 2 : 0,
    maximumFractionDigits: hasDecimals ? 2 : 0,
  });
  return val < 0 ? `(${formatted})` : formatted;
}

type PreviewStmtTab = 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets' | 'custom';

export const ExcelStatementsUploadStudio: React.FC<ExcelStatementsUploadStudioProps> = ({
  companyProfile,
  assumptions,
  parsedWorkbook,
  onSetParsedWorkbook,
  excelUploadSnapshot,
  isExcelStatementsApplied,
  onApplyUploadedWorkbook,
  onRevertExcelSnapshot,
  onOpenCompanyModal,
  onGoToStatements,
  selectedHistoricalYears = [],
  selectedProjectedYears = [],
  onToggleHistoricalYear,
  onToggleProjectedYear,
  onSetHistoricalYears,
  onSetProjectedYears,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [lastFile, setLastFile] = useState<File | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [isApplyingReports, setIsApplyingReports] = useState(false);
  const [applyError, setApplyError] = useState<string | null>(null);
  const [appliedBanner, setAppliedBanner] = useState<string | null>(null);
  const [previewTab, setPreviewTab] = useState<PreviewStmtTab>('income');
  const [periodSyncMode, setPeriodSyncMode] = useState<ExcelPeriodSyncMode>('uploaded_only');
  const [showInlineYearSelector, setShowInlineYearSelector] = useState(false);
  const [yearSelections, setYearSelections] = useState<YearSelectionDecision[]>([]);
  const [metadataFlags, setMetadataFlags] = useState<MetadataApplyFlags>({
    companyName: false,
    registeredAddress: false,
    reportingCurrency: false,
    reportingUnit: false,
    financialYearEnd: false,
    auditorName: false,
  });

  useEffect(() => {
    if (!parsedWorkbook) {
      setYearSelections([]);
      return;
    }
    setYearSelections(
      parsedWorkbook.years.map(y => ({
        year: y.year,
        included: true,
        classification: y.classification,
      }))
    );
    const meta = parsedWorkbook.detectedMetadata || {};
    const isDefaultOrClean =
      companyProfile.companyName === 'Apex Industrial Holdings Ltd.' ||
      companyProfile.companyName === 'Your Company Name Ltd.' ||
      !companyProfile.companyName.trim();
    setMetadataFlags({
      companyName: Boolean(meta.companyName && isDefaultOrClean),
      registeredAddress: Boolean(meta.registeredAddress && isDefaultOrClean),
      reportingCurrency: Boolean(meta.reportingCurrency && isDefaultOrClean),
      reportingUnit: Boolean(meta.reportingUnit && isDefaultOrClean),
      financialYearEnd: Boolean(meta.financialYearEnd && isDefaultOrClean),
      auditorName: Boolean(meta.auditorName && isDefaultOrClean),
    });
  }, [parsedWorkbook]);

  const handleProcessFile = async (file: File) => {
    setLastFile(file);
    setUploadError(null);
    setAppliedBanner(null);
    setIsUploading(true);
    try {
      const parsed = await parseFinancialStatementsExcelViaAI(file);
      onSetParsedWorkbook(parsed);
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Failed to read uploaded Excel workbook.');
    } finally {
      setIsUploading(false);
    }
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void handleProcessFile(file);
    }
    e.target.value = '';
  };

  const toggleYearIncluded = (yr: number) => {
    setYearSelections(prev =>
      prev.map(s => (s.year === yr ? { ...s, included: !s.included } : s))
    );
  };

  const setYearClassification = (yr: number, classification: 'previous' | 'projected') => {
    setYearSelections(prev =>
      prev.map(s => (s.year === yr ? { ...s, classification } : s))
    );
  };

  const includedCount = yearSelections.filter(s => s.included).length;

  const extractedYearsAsc = useMemo(() => {
    if (!parsedWorkbook) return [] as UploadedExcelExtractedYear[];
    return [...parsedWorkbook.years].sort((a, b) => a.year - b.year);
  }, [parsedWorkbook]);

  const handleApplyClick = async () => {
    if (!parsedWorkbook || includedCount === 0 || isApplyingReports) return;
    setApplyError(null);
    setAppliedBanner(null);
    setIsApplyingReports(true);
    try {
      await onApplyUploadedWorkbook({
        parsedWorkbook,
        yearSelections,
        periodSyncMode,
        metadataFlags,
      });
      const prevYrs = yearSelections.filter(s => s.included && s.classification === 'previous').map(s => s.year);
      const projYrs = yearSelections.filter(s => s.included && s.classification === 'projected').map(s => s.year);
      setAppliedBanner(
        `AI verified & applied exact figures from "${parsedWorkbook.sourceFileName}" (${prevYrs.length} previous year${prevYrs.length === 1 ? '' : 's'}, ${projYrs.length} projected year${projYrs.length === 1 ? '' : 's'}, ${parsedWorkbook.customItems.length} custom line${parsedWorkbook.customItems.length === 1 ? '' : 's'}).`
      );
    } catch (err) {
      setApplyError(
        err instanceof Error
          ? err.message
          : 'Failed to verify uploaded statements and generate reports with AI. Please try again.'
      );
    } finally {
      setIsApplyingReports(false);
    }
  };

  const metaItems: Array<{
    key: keyof MetadataApplyFlags;
    label: string;
    detected: string | undefined;
    current: string;
  }> = parsedWorkbook
    ? [
        {
          key: 'companyName',
          label: 'Company Name',
          detected: parsedWorkbook.detectedMetadata.companyName,
          current: companyProfile.companyName,
        },
        {
          key: 'registeredAddress',
          label: 'Registered Address',
          detected: parsedWorkbook.detectedMetadata.registeredAddress,
          current: companyProfile.registeredAddress,
        },
        {
          key: 'reportingCurrency',
          label: 'Currency',
          detected: parsedWorkbook.detectedMetadata.reportingCurrency,
          current: companyProfile.reportingCurrency,
        },
        {
          key: 'reportingUnit',
          label: 'Reporting Unit',
          detected: parsedWorkbook.detectedMetadata.reportingUnit,
          current: companyProfile.reportingUnit,
        },
        {
          key: 'financialYearEnd',
          label: 'Financial Year End',
          detected: parsedWorkbook.detectedMetadata.financialYearEnd,
          current: companyProfile.financialYearEnd,
        },
        {
          key: 'auditorName',
          label: 'Auditor',
          detected: parsedWorkbook.detectedMetadata.auditorName,
          current: companyProfile.auditorName,
        },
      ]
    : [];

  const availableMetaItems = metaItems.filter(m => Boolean(m.detected));

  const renderPreviewRows = (
    stmt: Exclude<PreviewStmtTab, 'custom'>,
    fields: Array<{ key: string; label: string; bold?: boolean }>
  ) => {
    if (extractedYearsAsc.length === 0) return null;
    return (
      <div className="overflow-x-auto border border-slate-200 rounded-xl">
        <table className="w-full text-xs border-collapse">
          <thead>
            <tr className="bg-slate-100 border-b border-slate-200 text-slate-800">
              <th className="py-2 px-3 text-left font-semibold min-w-[230px]">Extracted Line Item</th>
              {extractedYearsAsc.map(y => {
                const sel = yearSelections.find(s => s.year === y.year);
                const cls = sel?.classification ?? y.classification;
                return (
                  <th key={y.year} className="py-2 px-3 text-right font-mono font-semibold min-w-[110px]">
                    FY {y.year} {cls === 'projected' ? '(P)' : ''}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100 tabular-nums">
            {fields.map(f => {
              const vals = extractedYearsAsc.map(y => {
                const sectionObj = y[stmt] as Record<string, number | undefined> | undefined;
                return sectionObj?.[f.key];
              });
              const hasAny = vals.some(v => v !== undefined);
              if (!hasAny) return null;
              return (
                <tr key={f.key} className={f.bold ? 'bg-slate-50/90 font-semibold text-slate-900' : 'hover:bg-slate-50/60'}>
                  <td className="py-1.5 px-3 text-slate-800">{f.label}</td>
                  {vals.map((v, idx) => (
                    <td key={extractedYearsAsc[idx].year} className="py-1.5 px-3 text-right font-mono text-slate-800">
                      {fmtExact(v)}
                    </td>
                  ))}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    );
  };

  return (
    <div className="bg-white/95 backdrop-blur-md border border-slate-200 rounded-2xl p-5 shadow-sm space-y-5">
      {/* Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-200 pb-4">
        <div className="space-y-1">
          <div className="flex flex-wrap items-center gap-2">
            <div className="w-8 h-8 rounded-lg bg-emerald-100 border border-emerald-200 flex items-center justify-center text-emerald-700">
              <FileSpreadsheet className="w-4 h-4" />
            </div>
            <h3 className="text-base font-bold text-slate-900">
              Upload Existing Financial Statements (Excel)
            </h3>
            <span className="inline-flex items-center gap-1 text-[11px] font-mono px-2 py-0.5 rounded bg-indigo-50 text-indigo-800 border border-indigo-200">
              <Sparkles className="w-3 h-3" />
              AI Exact Workbook Reader
            </span>
            {isExcelStatementsApplied && (
              <span className="inline-flex items-center gap-1 text-[11px] font-mono px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-200 font-semibold">
                <CheckCircle2 className="w-3 h-3" />
                Exact Excel Data Active
              </span>
            )}
          </div>
          <p className="text-xs text-slate-600">
            Upload your existing Excel workbook (.xlsx, .xls, .csv). AI extracts every number verbatim into Section 76, Previous Financials, and Projected Financials without altering, omitting, or inventing figures—while retaining your Entity Setup and Period Selection.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onOpenCompanyModal}
            className="px-3 py-1.5 rounded-lg bg-white hover:bg-slate-50 text-slate-700 border border-slate-300 text-xs font-semibold flex items-center gap-1.5"
          >
            <Building2 className="w-3.5 h-3.5 text-emerald-700" />
            Entity Setup
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.xlsm,.xlsb,.csv"
            onChange={handleFileInputChange}
            className="hidden"
          />
          <button
            type="button"
            disabled={isUploading}
            onClick={() => fileInputRef.current?.click()}
            className="px-3.5 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-semibold flex items-center gap-1.5 shadow-sm transition-colors"
          >
            {isUploading ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Upload className="w-3.5 h-3.5" />}
            {parsedWorkbook ? 'Upload Another Excel File' : 'Select Excel Workbook'}
          </button>
        </div>
      </div>

      {/* Dropzone */}
      <div
        onDragOver={e => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={e => {
          e.preventDefault();
          setIsDragging(false);
          const dropped = e.dataTransfer.files?.[0];
          if (dropped) void handleProcessFile(dropped);
        }}
        onClick={() => !isUploading && fileInputRef.current?.click()}
        className={`rounded-xl border-2 border-dashed p-5 text-center cursor-pointer transition-all ${
          isDragging
            ? 'border-emerald-500 bg-emerald-50/70'
            : 'border-slate-300 bg-slate-50/70 hover:border-emerald-400 hover:bg-emerald-50/30'
        }`}
      >
        {isUploading ? (
          <div className="flex flex-col items-center gap-2 py-2">
            <Loader2 className="w-7 h-7 text-emerald-600 animate-spin" />
            <div className="text-sm font-semibold text-slate-800">
              Reading worksheets &amp; extracting exact financial figures with AI...
            </div>
            <div className="text-xs text-slate-500 font-mono">
              {lastFile?.name}
            </div>
          </div>
        ) : (
          <div className="flex flex-col sm:flex-row items-center justify-center gap-3">
            <Upload className="w-6 h-6 text-emerald-700 shrink-0" />
            <div className="text-left">
              <div className="text-xs font-semibold text-slate-800">
                Drop your Excel financial statements (.xlsx, .xls, .csv) here or click to browse
              </div>
              <div className="text-[11px] text-slate-500">
                Supports single-sheet or multi-sheet workbooks containing Income Statement, Balance Sheet, Cash Flows, Equity, or Fixed Assets.
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Error */}
      {uploadError && (
        <div className="rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div className="flex items-start gap-2.5 text-xs text-rose-900">
            <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
            <span>{uploadError}</span>
          </div>
          {lastFile && (
            <button
              type="button"
              onClick={() => void handleProcessFile(lastFile)}
              className="px-3 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-semibold shrink-0"
            >
              Retry
            </button>
          )}
        </div>
      )}

      {/* Applied confirmation */}
      {appliedBanner && (
        <div className="rounded-xl border border-emerald-300 bg-emerald-50 px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
          <div className="flex items-start gap-2.5 text-xs text-emerald-900 font-medium">
            <ShieldCheck className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
            <span>{appliedBanner}</span>
          </div>
          <button
            type="button"
            onClick={onGoToStatements}
            className="px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold flex items-center gap-1.5 shrink-0"
          >
            View Statements
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Parsed Workbook Review & Controls */}
      {parsedWorkbook && (
        <div className="space-y-5">
          {/* Summary strip */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5">
              <div className="text-[10px] font-mono uppercase text-slate-500">Workbook</div>
              <div className="text-xs font-bold text-slate-900 truncate" title={parsedWorkbook.sourceFileName}>
                {parsedWorkbook.sourceFileName}
              </div>
              <div className="text-[11px] text-slate-500 font-mono">{parsedWorkbook.sheetNames.length} sheet(s)</div>
            </div>
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5">
              <div className="text-[10px] font-mono uppercase text-slate-500">Extracted Years</div>
              <div className="text-sm font-bold text-emerald-800 font-mono">
                {extractedYearsAsc.map(y => y.year).join(', ')}
              </div>
              <div className="text-[11px] text-slate-500">{includedCount} selected to import</div>
            </div>
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5">
              <div className="text-[10px] font-mono uppercase text-slate-500">Additional Custom Lines</div>
              <div className="text-sm font-bold text-indigo-800 font-mono">{parsedWorkbook.customItems.length}</div>
              <div className="text-[11px] text-slate-500">Preserved verbatim</div>
            </div>
            <div className="rounded-xl border border-slate-200 bg-slate-50 px-3 py-2.5">
              <div className="text-[10px] font-mono uppercase text-slate-500">Active Period Selection</div>
              <div className="text-[11px] font-mono text-slate-800">
                Prev: {(assumptions.selectedHistoricalYears || []).join(', ') || 'None'}
              </div>
              <div className="text-[11px] font-mono text-slate-600">
                Proj: {(assumptions.selectedProjectedYears || []).join(', ') || 'None'}
              </div>
            </div>
          </div>

          {parsedWorkbook.warnings.length > 0 && (
            <div className="rounded-xl border border-amber-200 bg-amber-50 px-4 py-2.5 text-xs text-amber-900 space-y-1">
              <div className="font-semibold flex items-center gap-1.5">
                <AlertTriangle className="w-3.5 h-3.5 text-amber-700" />
                Extraction Notes
              </div>
              <ul className="list-disc pl-5 space-y-0.5 text-[11px]">
                {parsedWorkbook.warnings.map((w, i) => (
                  <li key={i}>{w}</li>
                ))}
              </ul>
            </div>
          )}

          {/* 1. Active Entity Setup & Optional Metadata Sync */}
          <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="space-y-0.5">
                <div className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                  <Building2 className="w-3.5 h-3.5 text-emerald-700" />
                  Entity Setup &amp; Reporting Identity
                </div>
                <div className="text-[11px] text-slate-600">
                  Active: <strong className="text-slate-900">{companyProfile.companyName || 'Untitled Entity'}</strong> · {companyProfile.accountingFramework} · {companyProfile.reportingCurrency} in {companyProfile.reportingUnit} · FY End {companyProfile.financialYearEnd}
                </div>
              </div>
              <button
                type="button"
                onClick={onOpenCompanyModal}
                className="px-2.5 py-1 rounded-lg bg-white hover:bg-emerald-50 text-emerald-700 border border-slate-300 hover:border-emerald-300 text-[11px] font-semibold flex items-center gap-1"
              >
                <Building2 className="w-3 h-3" />
                Edit Entity Setup
              </button>
            </div>

            {availableMetaItems.length > 0 && (
              <div className="space-y-2 pt-2 border-t border-slate-200/80">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="text-[11px] font-semibold text-slate-800">
                    Detected Entity Metadata in Excel (Check fields to copy into Entity Setup)
                  </div>
                  <div className="flex items-center gap-2 text-[11px]">
                    <button
                      type="button"
                      onClick={() =>
                        setMetadataFlags({
                          companyName: Boolean(parsedWorkbook.detectedMetadata.companyName),
                          registeredAddress: Boolean(parsedWorkbook.detectedMetadata.registeredAddress),
                          reportingCurrency: Boolean(parsedWorkbook.detectedMetadata.reportingCurrency),
                          reportingUnit: Boolean(parsedWorkbook.detectedMetadata.reportingUnit),
                          financialYearEnd: Boolean(parsedWorkbook.detectedMetadata.financialYearEnd),
                          auditorName: Boolean(parsedWorkbook.detectedMetadata.auditorName),
                        })
                      }
                      className="text-emerald-700 hover:underline font-medium"
                    >
                      Use All Detected
                    </button>
                    <span className="text-slate-300">|</span>
                    <button
                      type="button"
                      onClick={() =>
                        setMetadataFlags({
                          companyName: false,
                          registeredAddress: false,
                          reportingCurrency: false,
                          reportingUnit: false,
                          financialYearEnd: false,
                          auditorName: false,
                        })
                      }
                      className="text-slate-600 hover:underline font-medium"
                    >
                      Keep Current Entity Setup
                    </button>
                  </div>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2">
                  {availableMetaItems.map(item => (
                    <label
                      key={item.key}
                      className="flex items-start gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 cursor-pointer hover:border-emerald-300"
                    >
                      <input
                        type="checkbox"
                        checked={metadataFlags[item.key]}
                        onChange={e =>
                          setMetadataFlags(prev => ({ ...prev, [item.key]: e.target.checked }))
                        }
                        className="mt-0.5 accent-emerald-600 rounded"
                      />
                      <div className="min-w-0 text-[11px]">
                        <div className="font-semibold text-slate-800">{item.label}</div>
                        <div className="text-emerald-800 font-medium truncate" title={item.detected}>
                          Excel: {item.detected}
                        </div>
                        <div className="text-slate-500 truncate" title={item.current}>
                          Current: {item.current}
                        </div>
                      </div>
                    </label>
                  ))}
                </div>
              </div>
            )}
          </div>

          {/* 2. Period Selection & Classification */}
          <div className="rounded-xl border border-slate-200 bg-white p-4 space-y-3">
            <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2">
              <div className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                <Calendar className="w-3.5 h-3.5 text-emerald-700" />
                Financial Period Selection &amp; Classification (Previous vs Projected)
              </div>
              <div className="flex flex-wrap items-center gap-2 text-[11px]">
                <label className="inline-flex items-center gap-1.5 cursor-pointer bg-slate-100 px-2.5 py-1 rounded-lg border border-slate-200">
                  <input
                    type="radio"
                    name="excelPeriodSyncMode"
                    checked={periodSyncMode === 'uploaded_only'}
                    onChange={() => setPeriodSyncMode('uploaded_only')}
                    className="accent-emerald-600"
                  />
                  <span>Use uploaded years</span>
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer bg-slate-100 px-2.5 py-1 rounded-lg border border-slate-200">
                  <input
                    type="radio"
                    name="excelPeriodSyncMode"
                    checked={periodSyncMode === 'keep_selected'}
                    onChange={() => setPeriodSyncMode('keep_selected')}
                    className="accent-emerald-600"
                  />
                  <span>Keep my Period Selection</span>
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer bg-slate-100 px-2.5 py-1 rounded-lg border border-slate-200">
                  <input
                    type="radio"
                    name="excelPeriodSyncMode"
                    checked={periodSyncMode === 'merge_with_current'}
                    onChange={() => setPeriodSyncMode('merge_with_current')}
                    className="accent-emerald-600"
                  />
                  <span>Merge uploaded &amp; selected</span>
                </label>
                {onToggleHistoricalYear && onToggleProjectedYear && onSetHistoricalYears && onSetProjectedYears && (
                  <button
                    type="button"
                    onClick={() => setShowInlineYearSelector(v => !v)}
                    className={`px-2.5 py-1 rounded-lg border font-semibold flex items-center gap-1 ${
                      showInlineYearSelector
                        ? 'bg-sky-600 text-white border-sky-600'
                        : 'bg-white text-sky-700 border-sky-300 hover:bg-sky-50'
                    }`}
                  >
                    <Calendar className="w-3 h-3" />
                    {showInlineYearSelector ? 'Hide Period Selector' : 'Edit Period Selection'}
                  </button>
                )}
              </div>
            </div>

            {showInlineYearSelector && onToggleHistoricalYear && onToggleProjectedYear && onSetHistoricalYears && onSetProjectedYears && (
              <YearSelectorControl
                selectedHistoricalYears={selectedHistoricalYears}
                selectedProjectedYears={selectedProjectedYears}
                onToggleHistoricalYear={onToggleHistoricalYear}
                onToggleProjectedYear={onToggleProjectedYear}
                onSetHistoricalYears={onSetHistoricalYears}
                onSetProjectedYears={onSetProjectedYears}
                financialYearEnd={companyProfile.financialYearEnd}
              />
            )}

            <div className="overflow-x-auto border border-slate-200 rounded-xl">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 border-b border-slate-200 text-slate-800">
                    <th className="py-2 px-3 text-left font-semibold">Include</th>
                    <th className="py-2 px-3 text-left font-semibold">Financial Year</th>
                    <th className="py-2 px-3 text-left font-semibold">Period Type</th>
                    <th className="py-2 px-3 text-right font-mono font-semibold">Sales Revenue</th>
                    <th className="py-2 px-3 text-right font-mono font-semibold">Net Profit</th>
                    <th className="py-2 px-3 text-right font-mono font-semibold">Total Assets</th>
                    <th className="py-2 px-3 text-right font-mono font-semibold">BS Check (A - L&amp;E)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 tabular-nums">
                  {extractedYearsAsc.map(y => {
                    const sel = yearSelections.find(s => s.year === y.year) || {
                      year: y.year,
                      included: true,
                      classification: y.classification,
                    };
                    const totA = y.balanceSheet.totalAssets;
                    const totLE = y.balanceSheet.totalLiabilitiesAndEquity;
                    const bsDiff =
                      totA !== undefined && totLE !== undefined
                        ? Math.round((totA - totLE) * 100) / 100
                        : undefined;
                    return (
                      <tr key={y.year} className={!sel.included ? 'opacity-45 bg-slate-50' : 'hover:bg-slate-50/70'}>
                        <td className="py-2 px-3">
                          <input
                            type="checkbox"
                            checked={sel.included}
                            onChange={() => toggleYearIncluded(y.year)}
                            className="accent-emerald-600 rounded cursor-pointer"
                          />
                        </td>
                        <td className="py-2 px-3 font-mono font-bold text-slate-900">
                          FY {y.year}
                          {y.columnHeaderRaw ? (
                            <span className="ml-1.5 text-[10px] font-normal text-slate-500">
                              ({y.columnHeaderRaw})
                            </span>
                          ) : null}
                        </td>
                        <td className="py-2 px-3">
                          <div className="inline-flex rounded-lg border border-slate-200 overflow-hidden text-[11px]">
                            <button
                              type="button"
                              onClick={() => setYearClassification(y.year, 'previous')}
                              className={`px-2.5 py-0.5 font-medium ${
                                sel.classification === 'previous'
                                  ? 'bg-emerald-600 text-white'
                                  : 'bg-white text-slate-600 hover:bg-slate-50'
                              }`}
                            >
                              Previous
                            </button>
                            <button
                              type="button"
                              onClick={() => setYearClassification(y.year, 'projected')}
                              className={`px-2.5 py-0.5 font-medium ${
                                sel.classification === 'projected'
                                  ? 'bg-blue-600 text-white'
                                  : 'bg-white text-slate-600 hover:bg-slate-50'
                              }`}
                            >
                              Projected
                            </button>
                          </div>
                        </td>
                        <td className="py-2 px-3 text-right font-mono text-slate-800">{fmtExact(y.income.revenue)}</td>
                        <td className="py-2 px-3 text-right font-mono text-slate-800">{fmtExact(y.income.netProfit)}</td>
                        <td className="py-2 px-3 text-right font-mono text-slate-800">{fmtExact(y.balanceSheet.totalAssets)}</td>
                        <td className="py-2 px-3 text-right font-mono">
                          {bsDiff === undefined ? (
                            <span className="text-slate-400">—</span>
                          ) : Math.abs(bsDiff) < 0.01 ? (
                            <span className="text-emerald-700 font-semibold">0</span>
                          ) : (
                            <span className="text-amber-700 font-semibold">{fmtExact(bsDiff)}</span>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>

          {/* 3. Extracted Data Verification Tabs */}
          <div className="space-y-3">
            <div className="flex flex-wrap items-center gap-1.5">
              {(
                [
                  { id: 'income', label: 'Income Statement' },
                  { id: 'balanceSheet', label: 'Balance Sheet' },
                  { id: 'cashFlow', label: 'Cash Flows' },
                  { id: 'equity', label: 'Changes in Equity' },
                  { id: 'fixedAssets', label: 'Fixed Assets' },
                  { id: 'custom', label: `Custom Lines (${parsedWorkbook.customItems.length})` },
                ] as const
              ).map(tab => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setPreviewTab(tab.id)}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold border transition-colors ${
                    previewTab === tab.id
                      ? 'bg-slate-900 text-white border-slate-900'
                      : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>

            {previewTab === 'income' &&
              renderPreviewRows('income', [
                { key: 'revenue', label: 'Sales Revenue', bold: true },
                { key: 'costOfSales', label: 'Cost of Sales / COGS' },
                { key: 'grossProfit', label: 'Gross Profit', bold: true },
                { key: 'operatingExpenses', label: 'Operating Expenses (excl. Depreciation)' },
                { key: 'depreciationExpense', label: 'Depreciation Expense' },
                { key: 'operatingProfit', label: 'Operating Profit (EBIT)', bold: true },
                { key: 'interestIncome', label: 'Other / Interest Income' },
                { key: 'financeCost', label: 'Finance Cost / Financial Expenses' },
                { key: 'profitBeforeTax', label: 'Profit Before Tax', bold: true },
                { key: 'taxExpense', label: 'Income Tax Expense / Provision' },
                { key: 'netProfit', label: 'Net Profit After Tax', bold: true },
              ])}

            {previewTab === 'balanceSheet' &&
              renderPreviewRows('balanceSheet', [
                { key: 'propertyPlantEquipment', label: 'Property, Plant & Equipment (NBV)' },
                { key: 'intangibleAssets', label: 'Intangible Assets' },
                { key: 'otherNonCurrentAssets', label: 'Other Non-Current Assets' },
                { key: 'totalNonCurrentAssets', label: 'Total Non-Current Assets', bold: true },
                { key: 'closingInventory', label: 'Inventories / Stock & Stores' },
                { key: 'tradeReceivables', label: 'Trade & Bills Receivable' },
                { key: 'otherReceivables', label: 'Advances, Deposits & Prepayments' },
                { key: 'otherCurrentAssets', label: 'Other Current Assets' },
                { key: 'cashAndEquivalents', label: 'Cash & Cash Equivalents' },
                { key: 'totalCurrentAssets', label: 'Total Current Assets', bold: true },
                { key: 'totalAssets', label: 'Total Assets', bold: true },
                { key: 'shareCapital', label: 'Share Capital / Closing Capital' },
                { key: 'retainedEarnings', label: 'Retained Earnings' },
                { key: 'reserves', label: 'Reserves & Surplus' },
                { key: 'totalEquity', label: 'Total Equity', bold: true },
                { key: 'longTermBorrowings', label: 'Long-Term Borrowings' },
                { key: 'totalNonCurrentLiabilities', label: 'Total Non-Current Liabilities', bold: true },
                { key: 'tradePayables', label: 'Trade & Accounts Payable' },
                { key: 'otherPayables', label: 'Other Payables & Liabilities for Expenses' },
                { key: 'shortTermBorrowings', label: 'Short-Term Borrowings' },
                { key: 'currentTaxPayable', label: 'Provision for Taxation' },
                { key: 'totalCurrentLiabilities', label: 'Total Current Liabilities', bold: true },
                { key: 'totalLiabilitiesAndEquity', label: 'Total Equity & Liabilities', bold: true },
              ])}

            {previewTab === 'cashFlow' &&
              renderPreviewRows('cashFlow', [
                { key: 'profitBeforeTax', label: 'Profit Before Tax / Net Income' },
                { key: 'adjDepreciation', label: 'Depreciation Add-back' },
                { key: 'netCashFromOperating', label: 'Net Cash from Operating Activities', bold: true },
                { key: 'purchasePPE', label: 'Acquisition / Purchase of PPE' },
                { key: 'salePPE', label: 'Disposal / Sale of PPE' },
                { key: 'netCashFromInvesting', label: 'Net Cash from Investing Activities', bold: true },
                { key: 'financingProceedsShares', label: 'Proceeds from Issue of Shares / Capital' },
                { key: 'financingProceedsBorrowings', label: 'Proceeds from Borrowings / Loan Received' },
                { key: 'repaymentOfBorrowings', label: 'Repayment of Borrowings (Magnitude)' },
                { key: 'financingDividendsPaid', label: 'Dividends / Drawings Paid' },
                { key: 'netCashFromFinancing', label: 'Net Cash from Financing Activities', bold: true },
                { key: 'netChangeInCash', label: 'Net Increase / (Decrease) in Cash', bold: true },
                { key: 'openingCash', label: 'Opening Cash & Cash Equivalents' },
                { key: 'closingCashCalculated', label: 'Closing Cash & Cash Equivalents', bold: true },
              ])}

            {previewTab === 'equity' &&
              renderPreviewRows('equity', [
                { key: 'openingShareCapital', label: 'Opening Share Capital / Capital' },
                { key: 'shareCapitalIssued', label: 'Share Capital Issued / Additional Capital' },
                { key: 'closingShareCapital', label: 'Closing Share Capital', bold: true },
                { key: 'openingRetainedEarnings', label: 'Opening Retained Earnings' },
                { key: 'netProfitForYear', label: 'Net Profit for the Year' },
                { key: 'dividendsPaid', label: 'Dividends / Drawings Paid' },
                { key: 'closingRetainedEarnings', label: 'Closing Retained Earnings', bold: true },
                { key: 'totalOpeningEquity', label: 'Total Opening Equity', bold: true },
                { key: 'totalClosingEquity', label: 'Total Closing Equity', bold: true },
              ])}

            {previewTab === 'fixedAssets' &&
              renderPreviewRows('fixedAssets', [
                { key: 'costOpening', label: 'Opening Cost' },
                { key: 'additions', label: 'Additions during Year' },
                { key: 'disposals', label: 'Disposals during Year' },
                { key: 'costClosing', label: 'Closing Cost', bold: true },
                { key: 'depOpening', label: 'Opening Accumulated Depreciation' },
                { key: 'depCharge', label: 'Depreciation Charged during Year' },
                { key: 'depDisposals', label: 'Depreciation on Disposals' },
                { key: 'depClosing', label: 'Closing Accumulated Depreciation', bold: true },
                { key: 'netBookValue', label: 'Net Book Value (WDV)', bold: true },
                { key: 'depRate', label: 'Depreciation Rate (%)' },
              ])}

            {previewTab === 'custom' && (
              parsedWorkbook.customItems.length === 0 ? (
                <div className="rounded-xl border border-slate-200 bg-slate-50 p-4 text-xs text-slate-600">
                  All line items in the uploaded workbook mapped directly to standard financial statement rows.
                </div>
              ) : (
                <div className="overflow-x-auto border border-slate-200 rounded-xl">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-100 border-b border-slate-200 text-slate-800">
                        <th className="py-2 px-3 text-left font-semibold">Statement / Section</th>
                        <th className="py-2 px-3 text-left font-semibold">Line Item Label</th>
                        {extractedYearsAsc.map(y => (
                          <th key={y.year} className="py-2 px-3 text-right font-mono font-semibold">
                            FY {y.year}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 tabular-nums">
                      {parsedWorkbook.customItems.map(ci => (
                        <tr key={ci.id} className="hover:bg-slate-50/70">
                          <td className="py-1.5 px-3 text-[11px] font-mono text-indigo-800">
                            {ci.statement} · {ci.section}
                          </td>
                          <td className="py-1.5 px-3 font-medium text-slate-900">{ci.label}</td>
                          {extractedYearsAsc.map(y => (
                            <td key={y.year} className="py-1.5 px-3 text-right font-mono text-slate-800">
                              {fmtExact(ci.valuesByYear[y.year])}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )
            )}
          </div>

          {/* Apply / Report Generation Error */}
          {applyError && (
            <div className="rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <div className="flex items-start gap-2.5 text-xs text-rose-900">
                <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                <span>{applyError}</span>
              </div>
              <button
                type="button"
                disabled={isApplyingReports || includedCount === 0}
                onClick={() => void handleApplyClick()}
                className="px-3 py-1 rounded-lg bg-rose-600 hover:bg-rose-700 disabled:opacity-50 text-white text-xs font-semibold shrink-0"
              >
                Retry AI Generation
              </button>
            </div>
          )}

          {/* Action Bar */}
          <div className="flex flex-wrap items-center justify-between gap-3 pt-3 border-t border-slate-200">
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                disabled={includedCount === 0 || isApplyingReports}
                onClick={() => void handleApplyClick()}
                className="px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-bold flex items-center gap-1.5 shadow-sm transition-colors"
              >
                {isApplyingReports ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    AI Verifying &amp; Generating Reports...
                  </>
                ) : (
                  <>
                    <Sparkles className="w-4 h-4" />
                    Apply Uploaded Statements &amp; Generate Reports
                  </>
                )}
              </button>

              {isExcelStatementsApplied && (
                <button
                  type="button"
                  onClick={onGoToStatements}
                  className="px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold flex items-center gap-1.5 transition-colors"
                >
                  Open Financial Statements
                  <ArrowRight className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {excelUploadSnapshot && (
                <button
                  type="button"
                  disabled={isApplyingReports}
                  onClick={() => {
                    onRevertExcelSnapshot();
                    setAppliedBanner(null);
                    setApplyError(null);
                  }}
                  className="px-3 py-1.5 rounded-lg bg-white hover:bg-amber-50 text-amber-800 border border-amber-300 text-xs font-semibold flex items-center gap-1.5"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Revert Pre-Upload Snapshot
                </button>
              )}
              <button
                type="button"
                disabled={isApplyingReports}
                onClick={() => {
                  onSetParsedWorkbook(null);
                  setAppliedBanner(null);
                  setApplyError(null);
                  setUploadError(null);
                }}
                className="px-3 py-1.5 rounded-lg bg-white hover:bg-rose-50 text-rose-700 border border-slate-300 hover:border-rose-300 text-xs font-medium flex items-center gap-1.5"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear Uploaded Workbook
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
