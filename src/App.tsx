/**
 * Financials with Tuhin
 * Section 76: Statement of Cash Flows and Expanded Financial Statement Generation & Export Facility
 * Lead Developer & Financial Architect: Mohammad Towhidul Akbar Tuhin
 * Officer, Sammilito Islami Bank PLC (Transferee of Assets & Liabilities of Union Bank PLC)
 * BBA, Heriot Watt University, UK · MBA, University of Chittagong
 */

import React, { useState, useMemo, useEffect, useCallback, useRef } from 'react';
import { HeaderNav } from './components/HeaderNav';
import { DeveloperFirstLookCard } from './components/DeveloperFirstLookCard';
import { StatementsViewer } from './components/StatementsViewer';
import { FinancialDataEntry } from './components/FinancialDataEntry';
import { StatementConfigView } from './components/StatementConfigModal';
import { ProjectionEngineView } from './components/ProjectionEngineView';
import { CashFlowReconciliationAudit } from './components/CashFlowReconciliationAudit';
import { CompanyProfileModal } from './components/CompanyProfileModal';
import { DeveloperProfileModal } from './components/DeveloperProfileModal';
import {
  INITIAL_COMPANY_PROFILE,
  DEFAULT_PROJECTION_ASSUMPTIONS,
  INITIAL_HISTORICAL_INPUTS,
  DEFAULT_STATEMENT_CONFIG_ITEMS,
  generateProjectedYears,
  generateYearDataForTargetYear,
  calculateScheduleOfFixedAssets,
  calculateIncomeStatement,
  calculateCashFlowStatement,
  calculateEquityStatement,
  calculateBalanceSheet,
  generateNotesToFinancialStatements,
  deriveDependentFinancials,
  recalculateYearOnLoanOrRateChange,
  calculateDriverAutoFillSeries,
  recalculateAllYearsWithUpdatedDriver,
  buildPreviousFormatData,
  buildPreviousComparativePairs,
  buildPreviousPairScopedNotes,
  buildProjectedFormatData,
  validateFinancialModel,
  calculateDebtServiceCoverage,
  implementRepaymentScheduleIntoModel,
  ImplementScheduleResult,
  STATEMENT_CONFIG_TO_OVERRIDE_KEY,
  FIXED_ASSET_CATEGORY_CONFIG_IDS,
  createCleanCaseCompanyProfile,
  createZeroHistoricalInputs,
  normalizeFinancialYearEnd,
  loadDefaultStatementConfig,
  saveStatementConfigAsDefault,
  clearSavedDefaultStatementConfig,
  computeComprehensiveLoanIntegration,
  buildAILoanAdjustmentRequestPayload,
  applyAIBasedLoanAdjustmentToModel,
  computeGradualProjectedLoanRepaymentPlan,
  applyProjectedLoanAmortizationToYears,
  recommendProjectedLoanRepaymentViaAI,
  buildStatementConfigForEntityType,
  applyEntityTypeLabelOverrides,
  normalizeOwnershipType,
} from './services/financialEngine';
import {
  runComprehensiveCharteredAudit,
  applyInstantAuditRectifications,
} from './services/charteredAuditEngine';
import {
  rebuildScheduleSummaries,
  applyScheduleMetadataCorrections,
  analyzeRepaymentSchedulePeriodWiseViaAI,
  applyAIPeriodAnalysisToSchedule,
} from './services/repaymentScheduleParser';
import { computeDeterministicLoanAdjustmentYears } from './services/deterministicLoanAdjustment';
import {
  exportCompletePackageExcel,
  exportCompletePackageWord,
  exportCompletePackagePdf,
  exportPreviousFinancialsExcel,
  exportPreviousFinancialsWord,
  exportPreviousFinancialsPdf,
  exportAllPreviousComparativePairsExcel,
  exportAllPreviousComparativePairsWord,
  exportAllPreviousComparativePairsPdf,
  exportProjectedFinancialsExcel,
  exportProjectedFinancialsWord,
  exportProjectedFinancialsPdf,
} from './services/exportService';
import {
  applyUploadedFinancialStatementsToModel,
  ExcelPeriodSyncMode,
  generateFinancialReportsFromUploadViaAI,
  MetadataApplyFlags,
  YearSelectionDecision,
} from './services/excelStatementImporter';
import {
  applyAutomaticInterconnectedCascade,
  applyApprovedReconciliationProposals,
  analyzeReconciliationViaAI,
  buildProtectedCellKey,
  buildProtectedConfigKey,
  buildProtectedCustomKey,
  buildProtectedDriverKey,
  buildProtectedFAKey,
  detectAllModelDiscrepancies,
  isTargetKeyProtected,
  registerProtectedInput,
  toggleProtectedInputLock,
} from './services/reconciliationEngine';
import {
  AIReconciliationSessionResult,
  AIReconciliationUndoSnapshot,
  AIUploadedReportGenerationResult,
  CompanyProfile,
  YearDataInput,
  ProjectionAssumptions,
  StatementConfigItem,
  StatementCellOverrides,
  StatementLabelOverrides,
  FinancialNoteItem,
  InputMode,
  PrimaryDriverKey,
  AutoFillConfigs,
  ProtectedUserInputEntry,
  ReconciliationChangeEvent,
  StatementFormatMode,
  ParsedRepaymentSchedule,
  RepaymentScheduleSnapshot,
  PreviousFormatYearData,
  FinancialYearEndOption,
  InstantRectificationSnapshot,
  LoanIntegrationReport,
  LoanUserVerificationOverrides,
  AILoanAdjustmentResult,
  UploadedExcelParsedWorkbook,
  ExcelUploadSnapshot,
  ProjectedLongTermLoanPlan,
} from './types/financial';

export default function App() {
  const [activeTab, setActiveTab] = useState<string>('statements');
  const [formatMode, setFormatMode] = useState<StatementFormatMode>('section76');
  const [companyProfile, setCompanyProfile] = useState<CompanyProfile>(INITIAL_COMPANY_PROFILE);
  const [assumptions, setAssumptions] = useState<ProjectionAssumptions>(DEFAULT_PROJECTION_ASSUMPTIONS);
  const [inputMode, setInputMode] = useState<InputMode>('manual');
  const [historicalYearsStore, setHistoricalYearsStore] = useState<Record<number, YearDataInput>>(() =>
    Object.fromEntries(INITIAL_HISTORICAL_INPUTS.map(item => [item.year, item]))
  );
  const [customProjectedOverrides, setCustomProjectedOverrides] = useState<Record<number, YearDataInput>>({});
  const [savedConfigInit] = useState(() => loadDefaultStatementConfig());
  const [statementConfig, setStatementConfig] = useState<StatementConfigItem[]>(() => savedConfigInit.items);
  const [hasSavedDefaultConfig, setHasSavedDefaultConfig] = useState<boolean>(() => savedConfigInit.hasSavedDefault);
  const [savedDefaultAt, setSavedDefaultAt] = useState<string | null>(() => savedConfigInit.savedAt);

  // Independent Auto-Fill Configurations for the 6 primary financial items (Section 76 Intelligent Year-Wise Filling)
  const [autoFillConfigs, setAutoFillConfigs] = useState<AutoFillConfigs>({});

  // Statement-level cell & label overrides for universal inline editing
  const [cellOverrides, setCellOverrides] = useState<StatementCellOverrides>({});
  const [labelOverrides, setLabelOverrides] = useState<StatementLabelOverrides>(() => {
    const next: StatementLabelOverrides = {};
    savedConfigInit.items.forEach(item => {
      const defItem = DEFAULT_STATEMENT_CONFIG_ITEMS.find(d => d.id === item.id);
      if (!defItem || item.label === defItem.label) return;
      const mapping = STATEMENT_CONFIG_TO_OVERRIDE_KEY[item.id];
      if (mapping) {
        next[`${mapping.stmt}_${mapping.field}`] = item.label;
        return;
      }
      const faIdx = FIXED_ASSET_CATEGORY_CONFIG_IDS.indexOf(
        item.id as (typeof FIXED_ASSET_CATEGORY_CONFIG_IDS)[number]
      );
      if (faIdx !== -1) {
        next[`fa_${faIdx}`] = item.label;
      }
    });
    return next;
  });
  const [noteEdits, setNoteEdits] = useState<Record<number, { title?: string; textDescription?: string }>>({});

  // Modals & New Case Reset state
  const [isProfileModalOpen, setIsProfileModalOpen] = useState(false);
  const [isDeveloperModalOpen, setIsDeveloperModalOpen] = useState(false);
  const [isNewCaseModalOpen, setIsNewCaseModalOpen] = useState(false);
  const [caseResetKey, setCaseResetKey] = useState(0);

  // Excel Financial Statements Upload, Exact Import & Pre-Upload Snapshot State
  const [parsedExcelWorkbook, setParsedExcelWorkbook] = useState<UploadedExcelParsedWorkbook | null>(null);
  const [excelUploadSnapshot, setExcelUploadSnapshot] = useState<ExcelUploadSnapshot | null>(null);
  const [isExcelStatementsApplied, setIsExcelStatementsApplied] = useState<boolean>(false);
  const [openExcelUploadStudio, setOpenExcelUploadStudio] = useState<boolean>(false);
  const [aiExcelReportResult, setAiExcelReportResult] = useState<AIUploadedReportGenerationResult | null>(null);

  // Repayment Schedule Upload, Implementation & Pre-Schedule Snapshot State
  const [parsedSchedule, setParsedSchedule] = useState<ParsedRepaymentSchedule | null>(null);
  const [scheduleSnapshot, setScheduleSnapshot] = useState<RepaymentScheduleSnapshot | null>(null);
  const [isScheduleImplemented, setIsScheduleImplemented] = useState<boolean>(false);
  const [lastImplementationResult, setLastImplementationResult] = useState<ImplementScheduleResult | null>(null);
  const [openScheduleStudio, setOpenScheduleStudio] = useState<boolean>(false);
  const [loanVerificationOverrides, setLoanVerificationOverrides] = useState<LoanUserVerificationOverrides>({});
  const [scheduleImplOptions, setScheduleImplOptions] = useState<{
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
    alignCustomHistoricalToSchedule: boolean;
  }>({
    autoIncludeScheduleYears: true,
    alignHistoricalScale: true,
    alignCustomHistoricalToSchedule: false,
  });
  const [aiLoanAdjustmentResult, setAiLoanAdjustmentResult] = useState<AILoanAdjustmentResult | null>(null);
  const [isAILoanAdjustmentRunning, setIsAILoanAdjustmentRunning] = useState<boolean>(false);
  const [aiLoanAdjustmentStatus, setAiLoanAdjustmentStatus] = useState<string | null>(null);
  const [aiLoanAdjustmentSuccess, setAiLoanAdjustmentSuccess] = useState<string | null>(null);
  const [aiLoanAdjustmentError, setAiLoanAdjustmentError] = useState<string | null>(null);
  const aiLoanAdjustmentActiveRef = useRef<boolean>(false);
  const scheduleVersionRef = useRef<number>(0);

  const [isAIPeriodAnalysisRunning, setIsAIPeriodAnalysisRunning] = useState<boolean>(false);
  const [aiPeriodAnalysisStatus, setAiPeriodAnalysisStatus] = useState<string | null>(null);
  const [aiPeriodAnalysisError, setAiPeriodAnalysisError] = useState<string | null>(null);
  const activeFyEndRef = useRef<FinancialYearEndOption>(normalizeFinancialYearEnd(companyProfile.financialYearEnd));
  const periodAnalysisAbortRef = useRef<AbortController | null>(null);
  useEffect(() => {
    activeFyEndRef.current = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
  }, [companyProfile.financialYearEnd]);

  // Chartered Accountancy Audit & Instant Rectification State
  const [rectificationSnapshot, setRectificationSnapshot] = useState<InstantRectificationSnapshot | null>(null);
  const [lastAuditRunAt, setLastAuditRunAt] = useState<string | null>(null);
  const [lastRectificationAppliedCount, setLastRectificationAppliedCount] = useState<number | null>(null);

  // AI Automatic Financial Statement Reconciliation & User-Input Protection State
  const [protectedUserInputs, setProtectedUserInputs] = useState<Record<string, ProtectedUserInputEntry>>({});
  const [recentChangeEvents, setRecentChangeEvents] = useState<ReconciliationChangeEvent[]>([]);
  const [autoCascadeEnabled, setAutoCascadeEnabled] = useState<boolean>(true);
  const [aiReconciliationResult, setAiReconciliationResult] = useState<AIReconciliationSessionResult | null>(null);
  const [isAIReconciling, setIsAIReconciling] = useState<boolean>(false);
  const [aiReconciliationError, setAiReconciliationError] = useState<string | null>(null);
  const [aiReconciliationSnapshot, setAiReconciliationSnapshot] = useState<AIReconciliationUndoSnapshot | null>(null);

  // Projected Long-Term Loan Gradual Amortization & AI Schedule Recommendation State
  const [aiProjLoanPreview, setAiProjLoanPreview] = useState<ProjectedLongTermLoanPlan | null>(null);
  const [isRecommendingProjLoanAI, setIsRecommendingProjLoanAI] = useState<boolean>(false);
  const [aiProjLoanError, setAiProjLoanError] = useState<string | null>(null);
  const [projLoanUndoSnapshot, setProjLoanUndoSnapshot] = useState<{
    customProjectedOverrides: Record<number, YearDataInput>;
    cellOverrides: StatementCellOverrides;
  } | null>(null);
  const [appliedAILoanPlanInfo, setAppliedAILoanPlanInfo] = useState<{
    modelUsed?: string;
    fallbackUsed?: boolean;
    methodologySummary?: string;
    rationalesByYear: Record<number, string>;
  } | null>(null);

  // Derived: Active Historical Years based on user's flexible individual year selection
  const activeHistoricalInputs = useMemo(() => {
    const selectedHist = assumptions.selectedHistoricalYears && assumptions.selectedHistoricalYears.length > 0
      ? [...assumptions.selectedHistoricalYears].sort((a, b) => a - b)
      : INITIAL_HISTORICAL_INPUTS.map(h => h.year);

    const existingList = Object.values(historicalYearsStore).sort((a, b) => a.year - b.year);
    const resolved: YearDataInput[] = [];
    for (const yr of selectedHist) {
      if (historicalYearsStore[yr]) {
        resolved.push({ ...historicalYearsStore[yr], isProjected: false });
      } else {
        resolved.push(
          generateYearDataForTargetYear(
            yr,
            false,
            resolved.length > 0 ? resolved : existingList,
            assumptions
          )
        );
      }
    }
    return resolved;
  }, [assumptions, historicalYearsStore]);

  // Derived: Generate Projected Years based on user's selected projected years / horizon
  const baseYearInput = activeHistoricalInputs[activeHistoricalInputs.length - 1] || createZeroHistoricalInputs([2025])[0];
  const generatedProjected = useMemo(() => {
    const raw = generateProjectedYears(baseYearInput, assumptions);
    return raw.map((y, idx) => {
      const resolved = customProjectedOverrides[y.year] || y;
      const authorizedOverride = loanVerificationOverrides.authorizedAdditionalBorrowingsByYear?.[y.year];
      if (idx === 0 && !resolved.isUploadedExcelData) {
        const allowedProceeds = authorizedOverride !== undefined ? Math.max(0, authorizedOverride) : 0;
        const currProceeds = resolved.financingProceedsBorrowings || 0;
        if (Math.abs(currProceeds - allowedProceeds) > 0.005) {
          const delta = allowedProceeds - currProceeds;
          return {
            ...resolved,
            authorizedAdditionalBorrowings: allowedProceeds,
            financingProceedsBorrowings: allowedProceeds,
            cashFlowFromFinancing: Math.round(((resolved.cashFlowFromFinancing || 0) + delta + Number.EPSILON) * 100) / 100,
          };
        }
      }
      return resolved;
    });
  }, [baseYearInput, assumptions, customProjectedOverrides, loanVerificationOverrides.authorizedAdditionalBorrowingsByYear]);

  // Combined All Years (Selected Historical + Selected Projected)
  const allYearsInputs = useMemo(() => {
    return [...activeHistoricalInputs, ...generatedProjected];
  }, [activeHistoricalInputs, generatedProjected]);

  const calcOptions = useMemo(
    () => ({ statementConfig, cellOverrides }),
    [statementConfig, cellOverrides]
  );

  // Five Standard Financial Statements + Schedule of Fixed Assets Calculations
  const fixedAssetsSchedule = useMemo(() => {
    return calculateScheduleOfFixedAssets(allYearsInputs, calcOptions);
  }, [allYearsInputs, calcOptions]);

  const incomeStatements = useMemo(() => {
    return calculateIncomeStatement(allYearsInputs, fixedAssetsSchedule, calcOptions);
  }, [allYearsInputs, fixedAssetsSchedule, calcOptions]);

  const cashFlowStatements = useMemo(() => {
    return calculateCashFlowStatement(allYearsInputs, incomeStatements, fixedAssetsSchedule, calcOptions);
  }, [allYearsInputs, incomeStatements, fixedAssetsSchedule, calcOptions]);

  const equityStatements = useMemo(() => {
    return calculateEquityStatement(allYearsInputs, incomeStatements, calcOptions);
  }, [allYearsInputs, incomeStatements, calcOptions]);

  const balanceSheets = useMemo(() => {
    return calculateBalanceSheet(
      allYearsInputs,
      equityStatements,
      fixedAssetsSchedule,
      cashFlowStatements,
      calcOptions,
      incomeStatements
    );
  }, [allYearsInputs, equityStatements, fixedAssetsSchedule, cashFlowStatements, calcOptions, incomeStatements]);

  const defaultNotes = useMemo(() => {
    return generateNotesToFinancialStatements(
      companyProfile,
      allYearsInputs.map(y => y.year),
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      fixedAssetsSchedule,
      { statementConfig, labelOverrides, cellOverrides }
    );
  }, [companyProfile, allYearsInputs, incomeStatements, balanceSheets, cashFlowStatements, fixedAssetsSchedule, statementConfig, labelOverrides, cellOverrides]);

  const effectiveNotes = useMemo(() => {
    return defaultNotes.map(note => {
      const edit = noteEdits[note.noteNumber];
      return edit ? { ...note, ...edit } : note;
    });
  }, [defaultNotes, noteEdits]);

  // Exact Compliance Format Datasets (Previous Financials & Projected Financials)
  const previousFormatData = useMemo(() => {
    return buildPreviousFormatData(
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      calcOptions,
      companyProfile.financialYearEnd
    );
  }, [allYearsInputs, incomeStatements, balanceSheets, cashFlowStatements, equityStatements, fixedAssetsSchedule, calcOptions, companyProfile.financialYearEnd]);

  const previousComparativePairs = useMemo(() => {
    return buildPreviousComparativePairs(previousFormatData);
  }, [previousFormatData]);

  const getPairScopedNotes = useCallback((pairData: PreviousFormatYearData[]) => {
    return buildPreviousPairScopedNotes(
      companyProfile,
      pairData.map(d => d.year),
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      fixedAssetsSchedule,
      effectiveNotes,
      defaultNotes,
      { statementConfig, labelOverrides, cellOverrides }
    );
  }, [
    companyProfile,
    allYearsInputs,
    incomeStatements,
    balanceSheets,
    cashFlowStatements,
    fixedAssetsSchedule,
    effectiveNotes,
    defaultNotes,
    statementConfig,
    labelOverrides,
    cellOverrides,
  ]);

  const projectedFormatData = useMemo(() => {
    return buildProjectedFormatData(
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      calcOptions
    );
  }, [allYearsInputs, incomeStatements, balanceSheets, cashFlowStatements, equityStatements, fixedAssetsSchedule, calcOptions]);

  // Model-Wide Accounting & Fixed-Driver Validation
  const validationIssues = useMemo(() => {
    return validateFinancialModel(
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      calcOptions
    );
  }, [allYearsInputs, incomeStatements, balanceSheets, cashFlowStatements, equityStatements, fixedAssetsSchedule, calcOptions]);

  // Debt Service Coverage & Repayment Capacity Analysis
  const debtServiceCoverage = useMemo(() => {
    return calculateDebtServiceCoverage(
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      isScheduleImplemented ? parsedSchedule : null,
      calcOptions
    );
  }, [allYearsInputs, incomeStatements, balanceSheets, cashFlowStatements, isScheduleImplemented, parsedSchedule, calcOptions]);

  // Comprehensive Date-Wise Loan Recognition, Roll-Forward & 16-Item Pre-Output Validation Report
  const loanIntegrationReport: LoanIntegrationReport = useMemo(() => {
    const canReuseCalcStatements =
      Object.keys(cellOverrides).length === 0 && statementConfig.every(c => c.isVisible);
    return computeComprehensiveLoanIntegration({
      allYearsInputs,
      companyProfile,
      assumptions,
      parsedSchedule,
      isScheduleImplemented,
      verificationOverrides: loanVerificationOverrides,
      precomputedStatements: canReuseCalcStatements
        ? {
            fixedAssetsSchedule,
            incomeStatements,
            cashFlowStatements,
            equityStatements,
            balanceSheets,
          }
        : undefined,
    });
  }, [
    allYearsInputs,
    companyProfile,
    assumptions,
    parsedSchedule,
    isScheduleImplemented,
    loanVerificationOverrides,
    cellOverrides,
    statementConfig,
    fixedAssetsSchedule,
    incomeStatements,
    cashFlowStatements,
    equityStatements,
    balanceSheets,
  ]);

  // Comprehensive Chartered Accountancy Audit Report
  const charteredAuditReport = useMemo(() => {
    return runComprehensiveCharteredAudit({
      inputs: allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      debtServiceCoverage,
      assumptions,
      companyProfile,
      cellOverrides,
      statementConfig,
      parsedSchedule,
      isScheduleImplemented,
      loanIntegrationReport,
      loanVerificationOverrides,
    });
  }, [
    allYearsInputs,
    incomeStatements,
    balanceSheets,
    cashFlowStatements,
    equityStatements,
    fixedAssetsSchedule,
    debtServiceCoverage,
    assumptions,
    companyProfile,
    cellOverrides,
    statementConfig,
    parsedSchedule,
    isScheduleImplemented,
    loanIntegrationReport,
    loanVerificationOverrides,
  ]);

  // Continuous Discrepancy Detection & Root-Cause Tracing across all 5 Statements & Fixed Assets
  const detectedDiscrepancies = useMemo(() => {
    return detectAllModelDiscrepancies({
      allYearsInputs,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      statementConfig,
      cellOverrides,
      protectedUserInputs,
    });
  }, [
    allYearsInputs,
    incomeStatements,
    balanceSheets,
    cashFlowStatements,
    equityStatements,
    fixedAssetsSchedule,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
  ]);

  // Real-time Projected Long-Term Loan Gradual Amortization & Cash-Flow Capacity Plan
  const projectedLoanPlan = useMemo(() => {
    return computeGradualProjectedLoanRepaymentPlan({
      allYearsInputs,
      assumptions,
      statementConfig,
      cellOverrides,
      protectedUserInputs,
      ...(appliedAILoanPlanInfo
        ? {
            customRationalesByYear: appliedAILoanPlanInfo.rationalesByYear,
            mode: 'ai_recommended' as const,
            modelUsed: appliedAILoanPlanInfo.modelUsed,
            fallbackUsed: appliedAILoanPlanInfo.fallbackUsed,
            methodologySummary: appliedAILoanPlanInfo.methodologySummary,
          }
        : {}),
    });
  }, [
    allYearsInputs,
    assumptions,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
    appliedAILoanPlanInfo,
  ]);

  // Synchronize parsed schedule year-wise aggregation when FY end or model years change
  const modelYearsKey = useMemo(() => allYearsInputs.map(y => y.year).join(','), [allYearsInputs]);
  const lastScheduleSyncRef = useRef<{ schedule: ParsedRepaymentSchedule | null; key: string }>({
    schedule: null,
    key: '',
  });
  useEffect(() => {
    if (!parsedSchedule) {
      lastScheduleSyncRef.current = { schedule: null, key: '' };
      return;
    }
    const syncKey = `${companyProfile.financialYearEnd}|${modelYearsKey}|${Boolean(parsedSchedule.includePreEffectiveRows)}`;
    if (
      lastScheduleSyncRef.current.schedule === parsedSchedule &&
      lastScheduleSyncRef.current.key === syncKey
    ) {
      return;
    }
    const modelYears = modelYearsKey ? modelYearsKey.split(',').map(Number) : [];
    const rebuilt = rebuildScheduleSummaries(
      parsedSchedule.rows,
      parsedSchedule.metadata,
      companyProfile.financialYearEnd,
      modelYears,
      undefined,
      {
        includePreEffectiveRows: Boolean(parsedSchedule.includePreEffectiveRows),
        existingAiPeriodAnalysis: parsedSchedule.aiPeriodAnalysis,
      }
    );
    const prevKey = JSON.stringify({
      sums: parsedSchedule.annualSummaries,
      warns: parsedSchedule.validationWarnings,
      preCnt: parsedSchedule.preEffectiveDateRowsCount,
      aiSig: parsedSchedule.aiPeriodAnalysis?.rowsSignature,
    });
    const nextKey = JSON.stringify({
      sums: rebuilt.annualSummaries,
      warns: rebuilt.validationWarnings,
      preCnt: rebuilt.preEffectiveDateRowsCount,
      aiSig: rebuilt.aiPeriodAnalysis?.rowsSignature,
    });
    if (prevKey !== nextKey) {
      lastScheduleSyncRef.current = { schedule: rebuilt, key: syncKey };
      setParsedSchedule(rebuilt);
    } else {
      lastScheduleSyncRef.current = { schedule: parsedSchedule, key: syncKey };
    }
  }, [companyProfile.financialYearEnd, modelYearsKey, parsedSchedule]);

  const unlockYearDataRecord = useCallback(
    (
      rec: Record<number, YearDataInput>,
      options?: { clearDerivedScheduleHints?: boolean }
    ): Record<number, YearDataInput> => {
      const out: Record<number, YearDataInput> = {};
      for (const [k, item] of Object.entries(rec)) {
        const shouldStripDerivedLedger = Boolean(options?.clearDerivedScheduleHints && item.isScheduleDerivedLoanLedger);
        out[Number(k)] = {
          ...item,
          isScheduleLocked: false,
          schedulePrincipalLocked: undefined,
          scheduleFinanceCostLocked: undefined,
          ...(options?.clearDerivedScheduleHints
            ? {
                preEffectiveFinanceCost: undefined,
                capitalizedInterest: undefined,
              }
            : {}),
          ...(shouldStripDerivedLedger
            ? {
                hasCustomLongTermBorrowings: false,
                loanOpeningBalance: undefined,
                actualAdditionalDisbursements: undefined,
                actualPrincipalRepayments: undefined,
                isScheduleDerivedLoanLedger: undefined,
              }
            : {}),
        };
      }
      return out;
    },
    []
  );

  const clearCellOverridesForYears = useCallback((yearsToClear: number[]) => {
    if (yearsToClear.length === 0) return;
    const coveredSet = new Set(yearsToClear);
    setCellOverrides(prev => {
      let changed = false;
      const next: StatementCellOverrides = {};
      for (const [k, yrMap] of Object.entries(prev)) {
        const filteredYrMap: Record<number, number> = {};
        for (const [yrStr, val] of Object.entries(yrMap)) {
          if (!coveredSet.has(Number(yrStr))) {
            filteredYrMap[Number(yrStr)] = val;
          } else {
            changed = true;
          }
        }
        if (Object.keys(filteredYrMap).length > 0) {
          next[k] = filteredYrMap;
        }
      }
      return changed ? next : prev;
    });
  }, []);

  const runAutoAIPeriodAnalysis = useCallback(
    async (
      targetSchedule: ParsedRepaymentSchedule,
      targetFyEnd: FinancialYearEndOption,
      versionAtStart: number
    ) => {
      if (!targetSchedule.isValid || !targetSchedule.rows.some(r => !r.isDisbursement)) {
        return;
      }
      if (periodAnalysisAbortRef.current) {
        periodAnalysisAbortRef.current.abort();
      }
      const controller = new AbortController();
      periodAnalysisAbortRef.current = controller;

      setIsAIPeriodAnalysisRunning(true);
      setAiPeriodAnalysisError(null);
      setAiPeriodAnalysisStatus(
        `Analyzing ${targetSchedule.rows.filter(r => !r.isDisbursement).length} installment payment dates against ${targetFyEnd} reporting periods via Gemini AI...`
      );

      try {
        const analysis = await analyzeRepaymentSchedulePeriodWiseViaAI(
          targetSchedule,
          targetFyEnd,
          { signal: controller.signal }
        );

        if (
          scheduleVersionRef.current !== versionAtStart ||
          activeFyEndRef.current !== targetFyEnd
        ) {
          return;
        }

        const enriched = applyAIPeriodAnalysisToSchedule(targetSchedule, analysis);
        lastScheduleSyncRef.current = {
          schedule: enriched,
          key: `${targetFyEnd}|${modelYearsKey}|${Boolean(enriched.includePreEffectiveRows)}`,
        };
        setParsedSchedule(enriched);
        setAiPeriodAnalysisError(null);
        setAiPeriodAnalysisStatus(
          `AI Period-Wise Integration verified (${analysis.modelUsed} · ${targetFyEnd}): Inst. Profit mapped to Financial Expenses and Inst. Principal mapped to Repayment of Borrowings & Financing across ${analysis.periodAllocations.length} period(s).`
        );
      } catch (err) {
        if ((err as { name?: string })?.name === 'AbortError') {
          return;
        }
        if (
          scheduleVersionRef.current !== versionAtStart ||
          activeFyEndRef.current !== targetFyEnd
        ) {
          return;
        }
        const msg =
          err instanceof Error
            ? err.message
            : 'AI Period-Wise Repayment Schedule analysis could not be completed.';
        setAiPeriodAnalysisError(msg);
        setAiPeriodAnalysisStatus(null);
      } finally {
        if (periodAnalysisAbortRef.current === controller) {
          periodAnalysisAbortRef.current = null;
          setIsAIPeriodAnalysisRunning(false);
        }
      }
    },
    [modelYearsKey]
  );

  // Switch Financial Year-End ('June 30' | 'December 31') and re-sync implemented schedule & AI Loan Adjustment
  const syncRepaymentScheduleForFyEnd = useCallback(
    (nextFyEnd: FinancialYearEndOption) => {
      activeFyEndRef.current = nextFyEnd;
      if (!parsedSchedule || !parsedSchedule.isValid) return;
      scheduleVersionRef.current += 1;
      const versionAtSwitch = scheduleVersionRef.current;
      const modelYears = allYearsInputs.map(y => y.year);
      const rebuilt = rebuildScheduleSummaries(
        parsedSchedule.rows,
        parsedSchedule.metadata,
        nextFyEnd,
        modelYears,
        undefined,
        { includePreEffectiveRows: Boolean(parsedSchedule.includePreEffectiveRows) }
      );
      lastScheduleSyncRef.current = {
        schedule: rebuilt,
        key: `${nextFyEnd}|${modelYearsKey}|${Boolean(rebuilt.includePreEffectiveRows)}`,
      };
      setParsedSchedule(rebuilt);
      void runAutoAIPeriodAnalysis(rebuilt, nextFyEnd, versionAtSwitch);

      if (isScheduleImplemented && rebuilt.isValid) {
        const cleanHist = unlockYearDataRecord(historicalYearsStore, { clearDerivedScheduleHints: true });
        const cleanProj = unlockYearDataRecord(customProjectedOverrides, { clearDerivedScheduleHints: true });

        if (aiLoanAdjustmentResult) {
          const histOrdered = (assumptions.selectedHistoricalYears || [])
            .slice()
            .sort((a, b) => a - b)
            .map(y => cleanHist[y])
            .filter(Boolean);
          const baseHist = histOrdered[histOrdered.length - 1] || activeHistoricalInputs[activeHistoricalInputs.length - 1];
          const projFallback = baseHist ? generateProjectedYears(baseHist, assumptions) : [];
          const projOrdered = (assumptions.selectedProjectedYears || [])
            .slice()
            .sort((a, b) => a - b)
            .map(y => cleanProj[y] || projFallback.find(p => p.year === y))
            .filter(Boolean) as YearDataInput[];
          const unlockedInputs = [...histOrdered, ...projOrdered];

          const payload = buildAILoanAdjustmentRequestPayload({
            schedule: rebuilt,
            allYearsInputs: unlockedInputs.length > 0 ? unlockedInputs : allYearsInputs,
            financialYearEnd: nextFyEnd,
            assumptions,
            verificationOverrides: loanVerificationOverrides,
            autoIncludeScheduleYears: scheduleImplOptions.autoIncludeScheduleYears,
          });
          const invAmt =
            payload.schedule.rescheduledPrincipal ??
            payload.schedule.investmentMade ??
            payload.schedule.grandTotalPrincipal;
          const detPlan = computeDeterministicLoanAdjustmentYears({
            financialYearEnd: payload.financialYearEnd,
            applicableInterestRatePct: payload.applicableInterestRatePct,
            investmentAmount: invAmt,
            openingOutstandingPrincipal: payload.schedule.openingOutstandingPrincipal ?? invAmt,
            originalLoanAmount: payload.schedule.originalLoanAmount ?? 0,
            disbursementDateRaw: payload.schedule.disbursementDate ?? payload.schedule.effectiveDateISO,
            effectiveDateISO: payload.schedule.effectiveDateISO,
            grandTotalPrincipal: payload.schedule.grandTotalPrincipal,
            grandTotalProfit: payload.schedule.grandTotalProfit,
            annualSummaries: payload.schedule.annualSummaries,
            modelYears: payload.modelYears,
          });

          const syncedAiPlan: AILoanAdjustmentResult = {
            generatedAt: new Date().toISOString(),
            appliedAt: new Date().toISOString(),
            modelUsed: aiLoanAdjustmentResult.modelUsed,
            methodologySummary: detPlan.methodologySummary,
            disbursementDateISO: detPlan.disbursementDateISO,
            reportingYearEnd: detPlan.reportingYearEnd,
            investmentAmount: detPlan.investmentAmount,
            applicableInterestRatePct: detPlan.applicableInterestRatePct,
            isFinalProjectedYearNil: detPlan.isFinalProjectedYearNil,
            years: detPlan.years,
            fallbackUsed: aiLoanAdjustmentResult.fallbackUsed,
            deterministicVerified: true,
          };

          const aiRes = applyAIBasedLoanAdjustmentToModel({
            aiPlan: syncedAiPlan,
            schedule: rebuilt,
            historicalYearsStore: cleanHist,
            customProjectedOverrides: cleanProj,
            assumptions,
            autoIncludeScheduleYears: scheduleImplOptions.autoIncludeScheduleYears,
            alignHistoricalScale: scheduleImplOptions.alignHistoricalScale,
            verificationOverrides: loanVerificationOverrides,
            financialYearEnd: nextFyEnd,
          });
          setHistoricalYearsStore(aiRes.historicalYearsStore);
          setCustomProjectedOverrides(aiRes.customProjectedOverrides);
          setAssumptions(aiRes.assumptions);
          setLastImplementationResult(aiRes);
          setAiLoanAdjustmentResult(syncedAiPlan);
          setAiLoanAdjustmentSuccess(
            `Loan Adjustment automatically re-aligned to ${nextFyEnd} reporting periods across ${syncedAiPlan.years.length} years with 0.00 Balance Sheet variance and NIL terminal debt.`
          );
          clearCellOverridesForYears(
            Array.from(new Set([...(lastImplementationResult?.coveredYears || []), ...aiRes.coveredYears]))
          );
          return;
        }

        const res = implementRepaymentScheduleIntoModel({
          schedule: rebuilt,
          historicalYearsStore: cleanHist,
          customProjectedOverrides: cleanProj,
          assumptions,
          autoIncludeScheduleYears: scheduleImplOptions.autoIncludeScheduleYears,
          alignHistoricalScale: scheduleImplOptions.alignHistoricalScale,
          alignCustomHistoricalToSchedule: scheduleImplOptions.alignCustomHistoricalToSchedule,
          verificationOverrides: loanVerificationOverrides,
          financialYearEnd: nextFyEnd,
        });
        setHistoricalYearsStore(res.historicalYearsStore);
        setCustomProjectedOverrides(res.customProjectedOverrides);
        setAssumptions(res.assumptions);
        setLastImplementationResult(res);
        clearCellOverridesForYears(
          Array.from(new Set([...(lastImplementationResult?.coveredYears || []), ...res.coveredYears]))
        );
      }
    },
    [
      parsedSchedule,
      allYearsInputs,
      modelYearsKey,
      isScheduleImplemented,
      aiLoanAdjustmentResult,
      historicalYearsStore,
      customProjectedOverrides,
      activeHistoricalInputs,
      assumptions,
      loanVerificationOverrides,
      scheduleImplOptions,
      lastImplementationResult,
      unlockYearDataRecord,
      clearCellOverridesForYears,
      runAutoAIPeriodAnalysis,
    ]
  );

  const handleChangeFinancialYearEnd = useCallback(
    (nextFyEnd: FinancialYearEndOption) => {
      const normalized = normalizeFinancialYearEnd(nextFyEnd);
      if (normalizeFinancialYearEnd(companyProfile.financialYearEnd) === normalized) return;
      activeFyEndRef.current = normalized;
      setCompanyProfile(prev => ({ ...prev, financialYearEnd: normalized }));
      syncRepaymentScheduleForFyEnd(normalized);
    },
    [companyProfile.financialYearEnd, syncRepaymentScheduleForFyEnd]
  );

  const handleSaveCompanyProfile = useCallback(
    (updatedProfile: CompanyProfile) => {
      const normalizedFy = normalizeFinancialYearEnd(updatedProfile.financialYearEnd);
      const fyChanged = normalizeFinancialYearEnd(companyProfile.financialYearEnd) !== normalizedFy;
      const prevOwnership = normalizeOwnershipType(companyProfile.ownershipType);
      const nextOwnership = normalizeOwnershipType(updatedProfile.ownershipType);
      const entityTypeChanged = updatedProfile.entityType !== companyProfile.entityType;
      const ownershipTypeChanged = nextOwnership !== prevOwnership;
      activeFyEndRef.current = normalizedFy;
      setCompanyProfile({
        ...updatedProfile,
        ownershipType: nextOwnership,
        financialYearEnd: normalizedFy,
      });
      if (entityTypeChanged || ownershipTypeChanged) {
        const activeYears = allYearsInputs.map(y => y.year);
        const nextConfig = buildStatementConfigForEntityType(
          updatedProfile.entityType,
          statementConfig,
          activeYears,
          nextOwnership
        );
        setStatementConfig(nextConfig);
        setLabelOverrides(prev =>
          applyEntityTypeLabelOverrides(
            updatedProfile.entityType,
            companyProfile.entityType,
            nextConfig,
            prev,
            nextOwnership,
            prevOwnership
          )
        );
      }
      if (fyChanged) {
        syncRepaymentScheduleForFyEnd(normalizedFy);
      }
    },
    [
      companyProfile.financialYearEnd,
      companyProfile.entityType,
      companyProfile.ownershipType,
      syncRepaymentScheduleForFyEnd,
      statementConfig,
      allYearsInputs,
    ]
  );

  // Unified Assumptions Updater (keeps Horizon slider, selectedProjectedYears & uploaded Repayment Schedule dynamically synchronized)
  const handleUpdateAssumptions = (updated: ProjectionAssumptions) => {
    const countChanged = updated.projectedYearsCount !== assumptions.projectedYearsCount;
    const sameProjArray = updated.selectedProjectedYears === assumptions.selectedProjectedYears;
    const histYears = updated.selectedHistoricalYears && updated.selectedHistoricalYears.length > 0
      ? [...updated.selectedHistoricalYears].sort((a, b) => a - b)
      : activeHistoricalInputs.map(y => y.year);
    const maxHist = histYears[histYears.length - 1] || 2025;

    let nextProjYears = updated.selectedProjectedYears;
    if (countChanged && sameProjArray) {
      const targetCount = Math.max(1, updated.projectedYearsCount);
      nextProjYears = Array.from({ length: targetCount }, (_, i) => maxHist + 1 + i);
    }

    const nextAssumptions: ProjectionAssumptions = {
      ...updated,
      historicalYearsCount: histYears.length,
      selectedHistoricalYears: histYears,
      selectedProjectedYears: nextProjYears,
      projectedYearsCount: nextProjYears ? nextProjYears.length : updated.projectedYearsCount,
    };

    const rateChanged = (updated.loanInterestRatePct ?? 15.5) !== (assumptions.loanInterestRatePct ?? 15.5);
    const opChanged =
      updated.revenueGrowthRate !== assumptions.revenueGrowthRate ||
      updated.grossMarginPct !== assumptions.grossMarginPct ||
      updated.opexPctOfRevenue !== assumptions.opexPctOfRevenue ||
      updated.depreciationRatePct !== assumptions.depreciationRatePct ||
      updated.taxRatePct !== assumptions.taxRatePct ||
      updated.receivableDays !== assumptions.receivableDays ||
      updated.inventoryDays !== assumptions.inventoryDays ||
      updated.payableDays !== assumptions.payableDays ||
      updated.capexPctOfRevenue !== assumptions.capexPctOfRevenue ||
      updated.dividendPayoutRatio !== assumptions.dividendPayoutRatio;

    if (isScheduleImplemented && parsedSchedule?.isValid && (countChanged || rateChanged || (inputMode === 'automatic' && opChanged))) {
      const nextVerif = rateChanged
        ? { ...loanVerificationOverrides, applicableInterestRatePct: nextAssumptions.loanInterestRatePct ?? 15.5 }
        : loanVerificationOverrides;
      if (rateChanged) {
        setLoanVerificationOverrides(nextVerif);
      }

      // Preserve pre-effective actual split hints in automatic mode while allowing operating drivers to recalculate cleanly
      const baseProjOverrides: Record<number, YearDataInput> = {};
      if (inputMode === 'automatic') {
        for (const [yrStr, item] of Object.entries(customProjectedOverrides)) {
          if (
            item.preEffectiveActualDisbursements !== undefined ||
            item.preEffectiveActualPrincipalRepayments !== undefined ||
            item.preEffectiveFinanceCost !== undefined
          ) {
            baseProjOverrides[Number(yrStr)] = {
              ...item,
              salesRevenue: 0,
              isScheduleLocked: false,
              schedulePrincipalLocked: undefined,
              scheduleFinanceCostLocked: undefined,
            };
          }
        }
      } else {
        Object.assign(baseProjOverrides, unlockYearDataRecord(customProjectedOverrides));
      }

      const res = implementRepaymentScheduleIntoModel({
        schedule: parsedSchedule,
        historicalYearsStore: unlockYearDataRecord(historicalYearsStore),
        customProjectedOverrides: baseProjOverrides,
        assumptions: nextAssumptions,
        autoIncludeScheduleYears: false,
        alignHistoricalScale: scheduleImplOptions.alignHistoricalScale,
        alignCustomHistoricalToSchedule: scheduleImplOptions.alignCustomHistoricalToSchedule,
        verificationOverrides: nextVerif,
        financialYearEnd: companyProfile.financialYearEnd,
      });
      setHistoricalYearsStore(res.historicalYearsStore);
      setCustomProjectedOverrides(res.customProjectedOverrides);
      setAssumptions(res.assumptions);
      setLastImplementationResult(res);
      return;
    }

    // Helper to keep any existing unprotected non-Excel customProjectedOverrides gradually amortized to 0.00 in final year
    const reSyncedOverrides = (() => {
      if (isScheduleImplemented || Object.keys(customProjectedOverrides).length === 0) {
        return null;
      }
      const nextHistOrdered = (nextAssumptions.selectedHistoricalYears || histYears)
        .slice()
        .sort((a, b) => a - b)
        .map(yr => historicalYearsStore[yr])
        .filter(Boolean);
      const baseHistForProj = nextHistOrdered[nextHistOrdered.length - 1] || baseYearInput;
      const freshProjList = generateProjectedYears(baseHistForProj, nextAssumptions);
      const workingProj = freshProjList.map(py => {
        const ov = customProjectedOverrides[py.year];
        if (!ov) return py;
        if (rateChanged && !ov.isScheduleLocked && !ov.isUploadedExcelData) {
          const prevRefIdx = freshProjList.findIndex(f => f.year === py.year);
          const prevRef = prevRefIdx > 0 ? customProjectedOverrides[freshProjList[prevRefIdx - 1].year] || freshProjList[prevRefIdx - 1] : baseHistForProj;
          return recalculateYearOnLoanOrRateChange(ov, prevRef, nextAssumptions, {
            loanRateOverridePct: nextAssumptions.loanInterestRatePct ?? 15.5,
            recalculateFinanceCostFromDebt: true,
          });
        }
        return ov;
      });
      const amortized = applyProjectedLoanAmortizationToYears({
        allYearsInputs: [...nextHistOrdered, ...workingProj],
        assumptions: nextAssumptions,
        protectedUserInputs,
      });
      const nextMap: Record<number, YearDataInput> = { ...customProjectedOverrides };
      for (const u of amortized.updatedYears) {
        if (u.isProjected && nextMap[u.year] && !nextMap[u.year].isUploadedExcelData && !nextMap[u.year].isScheduleLocked) {
          nextMap[u.year] = u;
        }
      }
      return nextMap;
    })();

    if (reSyncedOverrides) {
      setCustomProjectedOverrides(reSyncedOverrides);
    }
    setAiProjLoanPreview(null);
    setAssumptions(nextAssumptions);
  };

  // Explicit 1-Click Re-Price for Non-Schedule-Locked Existing & Projected Debt @ Loan Rate
  const handleApplyLoanRateToNonLockedYears = (ratePct: number) => {
    const nextAssumptions: ProjectionAssumptions = { ...assumptions, loanInterestRatePct: ratePct };
    setAssumptions(nextAssumptions);

    const updatedAll: YearDataInput[] = [];
    for (let i = 0; i < allYearsInputs.length; i++) {
      const y = allYearsInputs[i];
      const prev = i > 0 ? updatedAll[i - 1] : null;
      if (!y.isScheduleLocked && (y.longTermBorrowings + y.shortTermBorrowings > 0 || y.financeCost > 0)) {
        updatedAll.push(
          recalculateYearOnLoanOrRateChange(y, prev, nextAssumptions, {
            loanRateOverridePct: ratePct,
            recalculateFinanceCostFromDebt: true,
          })
        );
      } else {
        updatedAll.push(y);
      }
    }

    setHistoricalYearsStore(prev => {
      const next = { ...prev };
      updatedAll.filter(y => !y.isProjected).forEach(y => {
        next[y.year] = { ...y, isProjected: false };
      });
      return next;
    });
    if (Object.keys(customProjectedOverrides).length > 0) {
      setCustomProjectedOverrides(prev => {
        const next = { ...prev };
        updatedAll.filter(y => y.isProjected && next[y.year]).forEach(y => {
          next[y.year] = y;
        });
        return next;
      });
    }
  };

  // Chartered Accountancy Audit & Instant Rectification Handlers
  const handleRunCharteredAudit = () => {
    setLastAuditRunAt(new Date().toISOString());
    setLastRectificationAppliedCount(null);
  };

  const handleInstantRectification = (findingIdsToApply?: string[]) => {
    setRectificationSnapshot({
      capturedAt: new Date().toISOString(),
      appliedFindingIds: findingIdsToApply || charteredAuditReport.findings.filter(f => f.isAutoRectifiable).map(f => f.id),
      historicalYearsStore: JSON.parse(JSON.stringify(historicalYearsStore)),
      customProjectedOverrides: JSON.parse(JSON.stringify(customProjectedOverrides)),
      assumptions: JSON.parse(JSON.stringify(assumptions)),
      cellOverrides: JSON.parse(JSON.stringify(cellOverrides)),
    });

    const result = applyInstantAuditRectifications({
      findingIdsToApply,
      allYearsInputs,
      historicalYearsStore,
      customProjectedOverrides,
      assumptions,
      cellOverrides,
      statementConfig,
      companyProfile,
      parsedSchedule,
      isScheduleImplemented,
    });

    setHistoricalYearsStore(result.historicalYearsStore);
    setCustomProjectedOverrides(result.customProjectedOverrides);
    setAssumptions(result.assumptions);
    setCellOverrides(result.cellOverrides);
    setLastAuditRunAt(result.postAuditReport.auditedAt);
    setLastRectificationAppliedCount(result.appliedFindingIds.length);
  };

  const handleUndoLastRectification = () => {
    if (!rectificationSnapshot) return;
    setHistoricalYearsStore(rectificationSnapshot.historicalYearsStore);
    setCustomProjectedOverrides(rectificationSnapshot.customProjectedOverrides);
    setAssumptions(rectificationSnapshot.assumptions);
    setCellOverrides(rectificationSnapshot.cellOverrides);
    setRectificationSnapshot(null);
    setLastRectificationAppliedCount(null);
    setLastAuditRunAt(new Date().toISOString());
  };

  // AI Automatic Financial Statement Reconciliation Handlers
  const appendChangeEvent = useCallback(
    (evt: Omit<ReconciliationChangeEvent, 'id' | 'timestamp'>) => {
      setRecentChangeEvents(prev => [
        {
          ...evt,
          id: `chg_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
          timestamp: new Date().toISOString(),
        },
        ...prev.slice(0, 19),
      ]);
    },
    []
  );

  const handleToggleProtectedKey = useCallback((key: string, isProtected: boolean) => {
    setProtectedUserInputs(prev => toggleProtectedInputLock(prev, key, isProtected));
  }, []);

  const handleRunAIReconciliation = useCallback(async () => {
    setIsAIReconciling(true);
    setAiReconciliationError(null);
    try {
      const result = await analyzeReconciliationViaAI({
        companyProfile,
        assumptions,
        allYearsInputs,
        incomeStatements,
        balanceSheets,
        cashFlowStatements,
        equityStatements,
        fixedAssetsSchedule,
        statementConfig,
        cellOverrides,
        protectedUserInputs,
        discrepancies: detectedDiscrepancies,
        recentChanges: recentChangeEvents,
      });
      setAiReconciliationResult(result);
    } catch (err) {
      setAiReconciliationError(
        err instanceof Error ? err.message : 'AI Automatic Statement Reconciliation failed.'
      );
    } finally {
      setIsAIReconciling(false);
    }
  }, [
    companyProfile,
    assumptions,
    allYearsInputs,
    incomeStatements,
    balanceSheets,
    cashFlowStatements,
    equityStatements,
    fixedAssetsSchedule,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
    detectedDiscrepancies,
    recentChangeEvents,
  ]);

  const applySelectedAIProposals = useCallback(
    (proposalsToApply: AIReconciliationSessionResult['proposals'], statusUpdate: 'approved' | 'modified', modifiedMap?: Record<string, number>) => {
      if (proposalsToApply.length === 0) return;
      const clone = <T,>(v: T): T =>
        typeof structuredClone === 'function' ? structuredClone(v) : JSON.parse(JSON.stringify(v));

      setAiReconciliationSnapshot(prev =>
        prev || {
          capturedAt: new Date().toISOString(),
          description: 'Pre-AI Reconciliation Snapshot',
          historicalYearsStore: clone(historicalYearsStore),
          customProjectedOverrides: clone(customProjectedOverrides),
          assumptions: clone(assumptions),
          cellOverrides: clone(cellOverrides),
          statementConfig: clone(statementConfig),
          protectedUserInputs: clone(protectedUserInputs),
        }
      );

      const prepared = proposalsToApply.map(p => ({
        ...p,
        status: statusUpdate,
        ...(modifiedMap && modifiedMap[p.id] !== undefined ? { userModifiedValue: modifiedMap[p.id] } : {}),
      }));

      const applied = applyApprovedReconciliationProposals({
        proposals: prepared,
        allYearsInputs,
        historicalYearsStore,
        customProjectedOverrides,
        cellOverrides,
        statementConfig,
        assumptions,
        protectedUserInputs,
      });

      setHistoricalYearsStore(applied.historicalYearsStore);
      setCustomProjectedOverrides(applied.customProjectedOverrides);
      setCellOverrides(applied.cellOverrides);
      setStatementConfig(applied.statementConfig);
      setProtectedUserInputs(applied.protectedUserInputs);

      const appliedById = new Map(prepared.map(p => [p.id, p]));
      setAiReconciliationResult(prev =>
        prev
          ? {
              ...prev,
              proposals: prev.proposals.map(p => appliedById.get(p.id) || p),
            }
          : prev
      );
    },
    [
      historicalYearsStore,
      customProjectedOverrides,
      assumptions,
      cellOverrides,
      statementConfig,
      protectedUserInputs,
      allYearsInputs,
    ]
  );

  const handleApproveAIProposal = useCallback(
    (proposalId: string) => {
      const target = aiReconciliationResult?.proposals.find(p => p.id === proposalId);
      if (!target) return;
      applySelectedAIProposals([target], 'approved');
    },
    [aiReconciliationResult, applySelectedAIProposals]
  );

  const handleModifyAndApproveAIProposal = useCallback(
    (proposalId: string, modifiedValue: number) => {
      const target = aiReconciliationResult?.proposals.find(p => p.id === proposalId);
      if (!target) return;
      applySelectedAIProposals([target], 'modified', { [proposalId]: modifiedValue });
    },
    [aiReconciliationResult, applySelectedAIProposals]
  );

  const handleRejectAIProposal = useCallback((proposalId: string) => {
    setAiReconciliationResult(prev =>
      prev
        ? {
            ...prev,
            proposals: prev.proposals.map(p => (p.id === proposalId ? { ...p, status: 'rejected' } : p)),
          }
        : prev
    );
  }, []);

  const handleApproveAllSafeAIProposals = useCallback(() => {
    const safeOnes = (aiReconciliationResult?.proposals || []).filter(
      p => p.status === 'pending' && !p.modifiesProtectedUserInput
    );
    if (safeOnes.length === 0) return;
    applySelectedAIProposals(safeOnes, 'approved');
  }, [aiReconciliationResult, applySelectedAIProposals]);

  const handleUndoAIReconciliation = useCallback(() => {
    if (!aiReconciliationSnapshot) return;
    setHistoricalYearsStore(aiReconciliationSnapshot.historicalYearsStore);
    setCustomProjectedOverrides(aiReconciliationSnapshot.customProjectedOverrides);
    setAssumptions(aiReconciliationSnapshot.assumptions);
    setCellOverrides(aiReconciliationSnapshot.cellOverrides);
    setStatementConfig(aiReconciliationSnapshot.statementConfig);
    setProtectedUserInputs(aiReconciliationSnapshot.protectedUserInputs);
    setAiReconciliationSnapshot(null);
    setAiReconciliationResult(null);
  }, [aiReconciliationSnapshot]);

  // Individual Year Selection Handlers (Previous & Projected, preserving uploaded schedule link)
  const syncImplementedScheduleForSelectedYears = (
    nextHistStore: Record<number, YearDataInput>,
    nextAssumptions: ProjectionAssumptions
  ): boolean => {
    if (!isScheduleImplemented || !parsedSchedule || !parsedSchedule.isValid) return false;
    const res = implementRepaymentScheduleIntoModel({
      schedule: parsedSchedule,
      historicalYearsStore: unlockYearDataRecord(nextHistStore),
      customProjectedOverrides: unlockYearDataRecord(customProjectedOverrides),
      assumptions: nextAssumptions,
      autoIncludeScheduleYears: false,
      alignHistoricalScale: scheduleImplOptions.alignHistoricalScale,
      alignCustomHistoricalToSchedule: scheduleImplOptions.alignCustomHistoricalToSchedule,
      verificationOverrides: loanVerificationOverrides,
      financialYearEnd: companyProfile.financialYearEnd,
    });
    setHistoricalYearsStore(res.historicalYearsStore);
    setCustomProjectedOverrides(res.customProjectedOverrides);
    setAssumptions(res.assumptions);
    setLastImplementationResult(res);
    return true;
  };

  // Synchronizes non-schedule-locked, non-Excel customProjectedOverrides whenever selected projected/historical years change
  const resyncCustomProjLoanHorizon = useCallback(
    (nextHistStore: Record<number, YearDataInput>, nextAssumptions: ProjectionAssumptions) => {
      if (Object.keys(customProjectedOverrides).length === 0) return;
      const histOrdered = (nextAssumptions.selectedHistoricalYears || [])
        .slice()
        .sort((a, b) => a - b)
        .map(yr => nextHistStore[yr])
        .filter(Boolean);
      const baseHist = histOrdered[histOrdered.length - 1] || baseYearInput;
      const freshProj = generateProjectedYears(baseHist, nextAssumptions);
      const workingProj = freshProj.map(py => customProjectedOverrides[py.year] || py);
      const amortized = applyProjectedLoanAmortizationToYears({
        allYearsInputs: [...histOrdered, ...workingProj],
        assumptions: nextAssumptions,
        protectedUserInputs,
      });
      setCustomProjectedOverrides(prev => {
        const next = { ...prev };
        for (const u of amortized.updatedYears) {
          if (u.isProjected && next[u.year] && !next[u.year].isUploadedExcelData && !next[u.year].isScheduleLocked) {
            next[u.year] = u;
          }
        }
        return next;
      });
      setAiProjLoanPreview(null);
    },
    [customProjectedOverrides, baseYearInput, protectedUserInputs]
  );

  const handleToggleHistoricalYear = (year: number) => {
    const current = activeHistoricalInputs.map(y => y.year);
    if (current.includes(year)) {
      if (current.length <= 1) return;
      const nextHist = current.filter(y => y !== year).sort((a, b) => a - b);
      const nextAssumptions: ProjectionAssumptions = {
        ...assumptions,
        historicalYearsCount: nextHist.length,
        selectedHistoricalYears: nextHist,
      };
      if (!syncImplementedScheduleForSelectedYears(historicalYearsStore, nextAssumptions)) {
        resyncCustomProjLoanHorizon(historicalYearsStore, nextAssumptions);
        setAssumptions(nextAssumptions);
      }
      return;
    }

    const updatedHistStore = { ...historicalYearsStore };
    if (!updatedHistStore[year]) {
      updatedHistStore[year] = customProjectedOverrides[year]?.isUploadedExcelData
        ? { ...customProjectedOverrides[year], isProjected: false }
        : generateYearDataForTargetYear(year, false, activeHistoricalInputs, assumptions);
    }
    const nextHist = [...current, year].sort((a, b) => a - b);
    const currentProj = (assumptions.selectedProjectedYears || generatedProjected.map(y => y.year)).filter(y => y !== year);
    const nextProj = currentProj.length > 0 ? currentProj : [nextHist[nextHist.length - 1] + 1];
    const nextAssumptions: ProjectionAssumptions = {
      ...assumptions,
      historicalYearsCount: nextHist.length,
      selectedHistoricalYears: nextHist,
      selectedProjectedYears: nextProj,
      projectedYearsCount: nextProj.length,
    };

    if (!syncImplementedScheduleForSelectedYears(updatedHistStore, nextAssumptions)) {
      setHistoricalYearsStore(updatedHistStore);
      resyncCustomProjLoanHorizon(updatedHistStore, nextAssumptions);
      setAssumptions(nextAssumptions);
    }
  };

  const handleToggleProjectedYear = (year: number) => {
    const current = assumptions.selectedProjectedYears || generatedProjected.map(y => y.year);
    let nextProj: number[];
    if (current.includes(year)) {
      if (current.length <= 1) return;
      nextProj = current.filter(y => y !== year).sort((a, b) => a - b);
    } else {
      nextProj = [...current, year].sort((a, b) => a - b);
    }

    const nextAssumptions: ProjectionAssumptions = {
      ...assumptions,
      selectedProjectedYears: nextProj,
      projectedYearsCount: nextProj.length,
    };
    if (!syncImplementedScheduleForSelectedYears(historicalYearsStore, nextAssumptions)) {
      resyncCustomProjLoanHorizon(historicalYearsStore, nextAssumptions);
      setAssumptions(nextAssumptions);
    }
  };

  const handleSetHistoricalYears = (years: number[]) => {
    const uniqueSorted = Array.from(new Set(years)).sort((a, b) => a - b);
    if (uniqueSorted.length === 0) return;

    const updatedHistStore = { ...historicalYearsStore };
    const seedList = Object.values(updatedHistStore).sort((a, b) => a.year - b.year);
    for (const yr of uniqueSorted) {
      if (!updatedHistStore[yr]) {
        updatedHistStore[yr] = customProjectedOverrides[yr]?.isUploadedExcelData
          ? { ...customProjectedOverrides[yr], isProjected: false }
          : generateYearDataForTargetYear(yr, false, seedList, assumptions);
        seedList.push(updatedHistStore[yr]);
        seedList.sort((a, b) => a.year - b.year);
      }
    }

    const filteredProj = (assumptions.selectedProjectedYears || generatedProjected.map(y => y.year)).filter(
      y => !uniqueSorted.includes(y)
    );
    const maxHist = uniqueSorted[uniqueSorted.length - 1];
    const nextProj = filteredProj.length > 0 ? filteredProj : [maxHist + 1];
    const nextAssumptions: ProjectionAssumptions = {
      ...assumptions,
      historicalYearsCount: uniqueSorted.length,
      selectedHistoricalYears: uniqueSorted,
      selectedProjectedYears: nextProj,
      projectedYearsCount: nextProj.length,
    };

    if (!syncImplementedScheduleForSelectedYears(updatedHistStore, nextAssumptions)) {
      setHistoricalYearsStore(updatedHistStore);
      resyncCustomProjLoanHorizon(updatedHistStore, nextAssumptions);
      setAssumptions(nextAssumptions);
    }
  };

  const handleSetProjectedYears = (years: number[]) => {
    const histSet = new Set(activeHistoricalInputs.map(y => y.year));
    const uniqueSorted = Array.from(new Set(years)).filter(y => !histSet.has(y)).sort((a, b) => a - b);
    if (uniqueSorted.length === 0) return;

    const nextAssumptions: ProjectionAssumptions = {
      ...assumptions,
      selectedProjectedYears: uniqueSorted,
      projectedYearsCount: uniqueSorted.length,
    };
    if (!syncImplementedScheduleForSelectedYears(historicalYearsStore, nextAssumptions)) {
      resyncCustomProjLoanHorizon(historicalYearsStore, nextAssumptions);
      setAssumptions(nextAssumptions);
    }
  };

  // Handler: Update Year Input (tracks Protected User Inputs, clears conflicting cellOverrides, and cascades changeable items)
  const handleUpdateYearData = (updated: YearDataInput) => {
    const prevObj = allYearsInputs.find(y => y.year === updated.year);
    let nextProtected = { ...protectedUserInputs };
    const changedFields: string[] = [];

    if (prevObj) {
      const numericKeys: (keyof YearDataInput)[] = [
        'salesRevenue',
        'costOfSales',
        'operatingExpenses',
        'closingInventory',
        'tradeReceivables',
        'otherReceivables',
        'otherCurrentAssets',
        'intangibleAssets',
        'tradePayables',
        'otherPayables',
        'shortTermBorrowings',
        'longTermBorrowings',
        'shareCapital',
        'dividendsPaid',
        'financeCost',
        'netProfit',
        'repaymentOfBorrowings',
        'fixedAssetsGross',
        'fixedAssetsAdditions',
        'fixedAssetsDisposals',
        'financingProceedsShares',
        'financingProceedsBorrowings',
        'cashFlowFromFinancing',
        'cashAndEquivalentsBS',
      ];
      for (const k of numericKeys) {
        const prevV = prevObj[k];
        const nextV = updated[k];
        if (typeof nextV === 'number' && prevV !== nextV) {
          changedFields.push(String(k));
          nextProtected = registerProtectedInput(nextProtected, {
            key: buildProtectedDriverKey(updated.year, String(k)),
            year: updated.year,
            statement: 'driver',
            field: String(k),
            label: String(k),
            value: nextV,
            source: 'driver_entry',
          });
        }
      }
      if (changedFields.length > 0) {
        setProtectedUserInputs(nextProtected);
      }
    }

    const nextHist = !updated.isProjected
      ? { ...historicalYearsStore, [updated.year]: { ...updated, isProjected: false } }
      : historicalYearsStore;
    const nextProj = updated.isProjected
      ? { ...customProjectedOverrides, [updated.year]: updated }
      : customProjectedOverrides;

    if (!updated.isProjected) {
      setHistoricalYearsStore(nextHist);
    } else {
      setCustomProjectedOverrides(nextProj);
    }

    const keysToClear = [
      'income_revenue',
      'income_financeCost',
      'income_netProfit',
      'bs_closingInventory',
      'bs_tradeReceivables',
      'bs_otherReceivables',
      'bs_otherCurrentAssets',
      'bs_intangibleAssets',
      'bs_tradePayables',
      'bs_otherPayables',
      'bs_shortTermBorrowings',
      'bs_longTermBorrowings',
      'bs_shareCapital',
      'bs_cashAndEquivalents',
      'cf_directlyEnteredFinancingCashFlow',
      'cf_repaymentOfBorrowings',
      'cf_financingRepaymentBorrowings',
      'cf_financingProceedsBorrowings',
      'cf_financingProceedsShares',
      'cf_adjFinanceCost',
      'cf_financeCostPaid',
      'eq_dividendsPaid',
    ];
    let workingOverrides = { ...cellOverrides };
    let ovChanged = false;
    for (const k of keysToClear) {
      if (workingOverrides[k]?.[updated.year] !== undefined) {
        const yrCopy = { ...workingOverrides[k] };
        delete yrCopy[updated.year];
        if (Object.keys(yrCopy).length === 0) delete workingOverrides[k];
        else workingOverrides[k] = yrCopy;
        ovChanged = true;
      }
    }

    let cascadedSummary: string[] = [];
    if (autoCascadeEnabled && changedFields.length > 0) {
      const updatedAll = allYearsInputs.map(y => (y.year === updated.year ? updated : y));
      const cascade = applyAutomaticInterconnectedCascade({
        allYearsInputs: updatedAll,
        historicalYearsStore: nextHist,
        customProjectedOverrides: nextProj,
        assumptions,
        cellOverrides: workingOverrides,
        statementConfig,
        protectedUserInputs: nextProtected,
        editedStatement: 'driver',
        editedField: changedFields[0],
        editedYear: updated.year,
      });
      workingOverrides = cascade.cellOverrides;
      cascadedSummary = cascade.cascadedSummary;
      ovChanged = true;
    }

    if (ovChanged) {
      setCellOverrides(workingOverrides);
    }

    if (changedFields.length > 0) {
      appendChangeEvent({
        action: 'edit',
        statement: 'driver',
        field: changedFields[0],
        label: changedFields.join(', '),
        year: updated.year,
        newValue: (updated as unknown as Record<string, number>)[changedFields[0]] ?? 0,
        autoCascadedCount: cascadedSummary.length,
        autoCascadedSummary: cascadedSummary,
      });
    }
  };

  // Handler: Apply Auto-Fill to all remaining years for a specific primary financial driver
  const handleApplyAutoFill = (
    driver: PrimaryDriverKey,
    baseYear: number,
    baseValue: number,
    customGrowthRate?: number
  ) => {
    // 1. Calculate the complete series across all years (both prior historical and future projected)
    const allYearsList = allYearsInputs.map(y => y.year);
    const series = calculateDriverAutoFillSeries(
      driver,
      baseYear,
      baseValue,
      allYearsList,
      assumptions,
      allYearsInputs,
      customGrowthRate
    );

    // 2. Re-derive all dependent financials chronologically maintaining 100% double-entry & cash flow integrity
    const updatedAllYears = recalculateAllYearsWithUpdatedDriver(
      allYearsInputs,
      driver,
      series,
      assumptions
    );

    // 3. Preserve schedule-locked years & protected user-entered inputs on other fields
    const guardedYears = updatedAllYears.map((y, idx) => {
      const orig = allYearsInputs[idx];
      if (!orig) return y;
      if (orig.isScheduleLocked && (driver === 'financeCost' || driver === 'repaymentOfBorrowings')) {
        return orig;
      }
      const preserved: YearDataInput = { ...y };
      const checkFields: (keyof YearDataInput)[] = [
        'salesRevenue',
        'costOfSales',
        'operatingExpenses',
        'closingInventory',
        'tradeReceivables',
        'otherReceivables',
        'otherCurrentAssets',
        'tradePayables',
        'otherPayables',
        'dividendsPaid',
        'financeCost',
        'netProfit',
        'repaymentOfBorrowings',
        'fixedAssetsGross',
        'longTermBorrowings',
        'shortTermBorrowings',
      ];
      for (const f of checkFields) {
        if (f !== driver && isTargetKeyProtected(buildProtectedDriverKey(orig.year, String(f)), protectedUserInputs, orig)) {
          (preserved as unknown as Record<string, unknown>)[f] = orig[f];
        }
      }
      return preserved;
    });

    setProtectedUserInputs(prev =>
      registerProtectedInput(prev, {
        key: buildProtectedDriverKey(baseYear, driver),
        year: baseYear,
        statement: 'driver',
        field: driver,
        label: driver,
        value: baseValue,
        source: 'autofill_anchor',
      })
    );

    // 4. Update both historical inputs store and custom projected overrides
    setHistoricalYearsStore(prev => {
      const nextStore = { ...prev };
      guardedYears.filter(y => !y.isProjected).forEach(y => {
        nextStore[y.year] = y;
      });
      return nextStore;
    });
    setCustomProjectedOverrides(prev => {
      const nextOverrides = { ...prev };
      guardedYears.filter(y => y.isProjected).forEach(y => {
        nextOverrides[y.year] = y;
      });
      return nextOverrides;
    });

    // 5. Save active Auto-Fill configuration for dynamic recalculation
    setAutoFillConfigs(prev => ({
      ...prev,
      [driver]: {
        driver,
        baseYear,
        baseValue,
        isActive: true,
        growthRatePct: customGrowthRate,
      },
    }));
  };

  // Handler: Clear / Deactivate Auto-Fill for a driver
  const handleClearAutoFill = (driver: PrimaryDriverKey) => {
    setAutoFillConfigs(prev => {
      const copy = { ...prev };
      delete copy[driver];
      return copy;
    });
  };

  // Handler: Update Any of the 6 Primary Financial Drivers or Long-Term Borrowings (Interconnected Calculation Engine)
  const handleUpdatePrimaryDriver = (year: number, driver: keyof YearDataInput, val: number) => {
    const isPrimaryDriver = (
      driver === 'salesRevenue' ||
      driver === 'closingInventory' ||
      driver === 'financeCost' ||
      driver === 'netProfit' ||
      driver === 'repaymentOfBorrowings' ||
      driver === 'fixedAssetsGross'
    );

    const yearIdx = allYearsInputs.findIndex(y => y.year === year);
    if (yearIdx === -1) return;

    const currentYearObj = allYearsInputs[yearIdx];
    if (currentYearObj.isScheduleLocked && (driver === 'financeCost' || driver === 'repaymentOfBorrowings')) {
      return;
    }

    // Dynamic Recalculation when Auto-Fill anchor base year is changed
    if (isPrimaryDriver) {
      const driverKey = driver as PrimaryDriverKey;
      const activeConfig = autoFillConfigs[driverKey];
      if (activeConfig && activeConfig.isActive && activeConfig.baseYear === year) {
        handleApplyAutoFill(driverKey, year, val, activeConfig.growthRatePct);
        return;
      }
    }

    const prevYearObj = yearIdx > 0 ? allYearsInputs[yearIdx - 1] : null;
    const isLoanBalanceEdit = driver === 'longTermBorrowings' || driver === 'shortTermBorrowings';

    let recomputedYear: YearDataInput;
    if (isLoanBalanceEdit) {
      const cleanVal = Math.max(0, val);
      recomputedYear = recalculateYearOnLoanOrRateChange(
        currentYearObj,
        prevYearObj,
        assumptions,
        {
          ...(driver === 'longTermBorrowings'
            ? { longTermBorrowings: cleanVal, hasCustomLongTermBorrowings: true }
            : { shortTermBorrowings: cleanVal, hasCustomShortTermBorrowings: true }),
          loanRateOverridePct: assumptions.loanInterestRatePct ?? 15.5,
          recalculateFinanceCostFromDebt: !currentYearObj.isScheduleLocked,
        }
      );
    } else {
      const updatedDrivers = {
        year: currentYearObj.year,
        isProjected: currentYearObj.isProjected,
        salesRevenue: driver === 'salesRevenue' ? val : currentYearObj.salesRevenue,
        closingInventory: driver === 'closingInventory' ? val : currentYearObj.closingInventory,
        financeCost: driver === 'financeCost' ? val : currentYearObj.financeCost,
        netProfit: driver === 'netProfit' ? val : currentYearObj.netProfit,
        repaymentOfBorrowings: driver === 'repaymentOfBorrowings' ? val : currentYearObj.repaymentOfBorrowings,
        fixedAssetsGross: driver === 'fixedAssetsGross' ? val : currentYearObj.fixedAssetsGross,
      };
      recomputedYear = deriveDependentFinancials(updatedDrivers, prevYearObj, assumptions, currentYearObj);
    }

    // Protect existing user-entered fields on the same year so recalculating one driver never silently overwrites another protected input
    const nextProtected = registerProtectedInput(protectedUserInputs, {
      key: buildProtectedDriverKey(year, String(driver)),
      year,
      statement: 'driver',
      field: String(driver),
      label: String(driver),
      value: val,
      source: 'driver_entry',
    });
    const protectedFieldsCheck: (keyof YearDataInput)[] = [
      'costOfSales',
      'operatingExpenses',
      'tradeReceivables',
      'otherReceivables',
      'otherCurrentAssets',
      'tradePayables',
      'otherPayables',
      'dividendsPaid',
      'fixedAssetsAdditions',
      'financeCost',
    ];
    for (const pf of protectedFieldsCheck) {
      if (pf !== driver && isTargetKeyProtected(buildProtectedDriverKey(year, String(pf)), nextProtected, currentYearObj)) {
        (recomputedYear as unknown as Record<string, unknown>)[pf] = currentYearObj[pf];
      }
    }
    setProtectedUserInputs(nextProtected);

    if (isLoanBalanceEdit) {
      const ovKey = driver === 'longTermBorrowings' ? 'bs_longTermBorrowings' : 'bs_shortTermBorrowings';
      setCellOverrides(prev => {
        if (prev[ovKey]?.[year] === undefined) return prev;
        const next = { ...prev };
        const yrCopy = { ...next[ovKey] };
        delete yrCopy[year];
        if (Object.keys(yrCopy).length === 0) delete next[ovKey];
        else next[ovKey] = yrCopy;
        return next;
      });
    }

    if (!currentYearObj.isProjected) {
      setHistoricalYearsStore(prev => ({
        ...prev,
        [year]: { ...recomputedYear, isProjected: false },
      }));
      // Cascade updated historical debt baseline across projected overrides via gradual amortization to 0.00 in final year
      if (isLoanBalanceEdit && Object.keys(customProjectedOverrides).length > 0) {
        setCustomProjectedOverrides(prev => {
          const updatedAllForAmort = allYearsInputs.map(y =>
            y.year === year ? { ...recomputedYear, isProjected: false } : prev[y.year] || y
          );
          const amortized = applyProjectedLoanAmortizationToYears({
            allYearsInputs: updatedAllForAmort,
            assumptions,
            protectedUserInputs: nextProtected,
          });
          const next = { ...prev };
          for (const u of amortized.updatedYears) {
            if (u.isProjected && next[u.year] && !next[u.year].isScheduleLocked && !next[u.year].isUploadedExcelData) {
              next[u.year] = u;
            }
          }
          return next;
        });
      }
    } else {
      setCustomProjectedOverrides(prev => ({
        ...prev,
        [year]: recomputedYear,
      }));
    }

    appendChangeEvent({
      action: 'edit',
      statement: 'driver',
      field: String(driver),
      label: String(driver),
      year,
      previousValue: (currentYearObj as unknown as Record<string, number>)[String(driver)],
      newValue: val,
      autoCascadedCount: 0,
      autoCascadedSummary: [],
    });
  };

  const applyRepaymentScheduleToModel = useCallback(
    (
      targetSchedule: ParsedRepaymentSchedule,
      options: {
        autoIncludeScheduleYears: boolean;
        alignHistoricalScale: boolean;
        alignCustomHistoricalToSchedule?: boolean;
      },
      overridesPatch?: {
        verificationOverrides?: LoanUserVerificationOverrides;
        customProjectedOverrides?: Record<number, YearDataInput>;
      },
      resetFromSnapshotBaseline = false
    ) => {
      if (!targetSchedule.isValid || !targetSchedule.rows.some(r => !r.isDisbursement)) return;

      const cloneData = <T,>(v: T): T =>
        typeof structuredClone === 'function' ? structuredClone(v) : JSON.parse(JSON.stringify(v));

      let activeSnapshot = scheduleSnapshot;
      if (!activeSnapshot) {
        activeSnapshot = {
          capturedAt: new Date().toISOString(),
          historicalYearsStore: cloneData(historicalYearsStore),
          customProjectedOverrides: cloneData(customProjectedOverrides),
          assumptions: cloneData(assumptions),
          autoFillConfigs: cloneData(autoFillConfigs),
          companyProfile: cloneData(companyProfile),
          cellOverrides: cloneData(cellOverrides),
        };
        setScheduleSnapshot(activeSnapshot);
      }

      const useCleanBaseline = resetFromSnapshotBaseline && Boolean(activeSnapshot);
      const baseHistStore = useCleanBaseline
        ? unlockYearDataRecord(activeSnapshot.historicalYearsStore)
        : unlockYearDataRecord(historicalYearsStore);
      const baseProjOverrides = useCleanBaseline
        ? unlockYearDataRecord(overridesPatch?.customProjectedOverrides ?? activeSnapshot.customProjectedOverrides)
        : unlockYearDataRecord(overridesPatch?.customProjectedOverrides ?? customProjectedOverrides);
      const baseAssumptions = useCleanBaseline ? cloneData(activeSnapshot.assumptions) : assumptions;

      const res = implementRepaymentScheduleIntoModel({
        schedule: targetSchedule,
        historicalYearsStore: baseHistStore,
        customProjectedOverrides: baseProjOverrides,
        assumptions: baseAssumptions,
        autoIncludeScheduleYears: options.autoIncludeScheduleYears,
        alignHistoricalScale: options.alignHistoricalScale,
        alignCustomHistoricalToSchedule: options.alignCustomHistoricalToSchedule,
        verificationOverrides: overridesPatch?.verificationOverrides ?? loanVerificationOverrides,
        financialYearEnd: companyProfile.financialYearEnd,
      });

      setHistoricalYearsStore(res.historicalYearsStore);
      setCustomProjectedOverrides(res.customProjectedOverrides);
      setAssumptions(res.assumptions);
      setInputMode('automatic');

      // Clear autoFillConfigs on schedule-driven metrics so schedule locks remain sovereign
      setAutoFillConfigs(prev => {
        const next = { ...prev };
        delete next.financeCost;
        delete next.repaymentOfBorrowings;
        return next;
      });

      if (useCleanBaseline) {
        const coveredSet = new Set(res.coveredYears);
        const restoredOverrides: StatementCellOverrides = {};
        for (const [k, yrMap] of Object.entries(activeSnapshot.cellOverrides)) {
          const filtered: Record<number, number> = {};
          for (const [yrStr, val] of Object.entries(yrMap)) {
            if (!coveredSet.has(Number(yrStr))) {
              filtered[Number(yrStr)] = val;
            }
          }
          if (Object.keys(filtered).length > 0) {
            restoredOverrides[k] = filtered;
          }
        }
        setCellOverrides(restoredOverrides);
      } else {
        // Clear stale statement cellOverrides for years covered by the implemented schedule
        clearCellOverridesForYears(res.coveredYears);
      }

      setIsScheduleImplemented(true);
      setLastImplementationResult(res);
    },
    [
      scheduleSnapshot,
      historicalYearsStore,
      customProjectedOverrides,
      assumptions,
      autoFillConfigs,
      companyProfile,
      cellOverrides,
      loanVerificationOverrides,
      unlockYearDataRecord,
      clearCellOverridesForYears,
    ]
  );

  // Handler: Set Uploaded / Edited / Loaded Repayment Schedule & Dynamically Link into Financial Statements
  const handleSetParsedSchedule = useCallback(
    (nextSchedule: ParsedRepaymentSchedule | null, options?: { preserveOverrides?: boolean }) => {
      scheduleVersionRef.current += 1;
      const versionAtSet = scheduleVersionRef.current;

      if (!nextSchedule) {
        if (periodAnalysisAbortRef.current) {
          periodAnalysisAbortRef.current.abort();
          periodAnalysisAbortRef.current = null;
        }
        setParsedSchedule(null);
        setLoanVerificationOverrides({});
        if (scheduleSnapshot) {
          setHistoricalYearsStore(scheduleSnapshot.historicalYearsStore);
          setCustomProjectedOverrides(scheduleSnapshot.customProjectedOverrides);
          setAssumptions(scheduleSnapshot.assumptions);
          setAutoFillConfigs(scheduleSnapshot.autoFillConfigs);
          setCompanyProfile(prev => ({
            ...scheduleSnapshot.companyProfile,
            financialYearEnd: prev.financialYearEnd,
          }));
          setCellOverrides(scheduleSnapshot.cellOverrides);
          setScheduleSnapshot(null);
        } else {
          setHistoricalYearsStore(prev => unlockYearDataRecord(prev));
          setCustomProjectedOverrides(prev => unlockYearDataRecord(prev));
        }
        setIsScheduleImplemented(false);
        setLastImplementationResult(null);
        setAiLoanAdjustmentResult(null);
        setAiLoanAdjustmentStatus(null);
        setAiLoanAdjustmentSuccess(null);
        setAiLoanAdjustmentError(null);
        setIsAIPeriodAnalysisRunning(false);
        setAiPeriodAnalysisStatus(null);
        setAiPeriodAnalysisError(null);
        return;
      }

      // Reject invalid/empty parsed schedules cleanly instead of silently reverting or partially applying
      if (!nextSchedule.isValid || !nextSchedule.rows.some(r => !r.isDisbursement)) {
        return;
      }

      const isReplacement = !options?.preserveOverrides;
      const effectiveOverrides: LoanUserVerificationOverrides = isReplacement
        ? {}
        : loanVerificationOverrides;

      if (isReplacement) {
        setLoanVerificationOverrides({});
      }

      const currentFyEnd = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
      activeFyEndRef.current = currentFyEnd;
      setParsedSchedule(nextSchedule);
      setAiLoanAdjustmentResult(null);
      setAiLoanAdjustmentStatus(null);
      setAiLoanAdjustmentSuccess(null);
      setAiLoanAdjustmentError(null);

      applyRepaymentScheduleToModel(
        nextSchedule,
        scheduleImplOptions,
        { verificationOverrides: effectiveOverrides },
        true
      );

      void runAutoAIPeriodAnalysis(nextSchedule, currentFyEnd, versionAtSet);
    },
    [
      scheduleSnapshot,
      scheduleImplOptions,
      loanVerificationOverrides,
      companyProfile.financialYearEnd,
      applyRepaymentScheduleToModel,
      unlockYearDataRecord,
      runAutoAIPeriodAnalysis,
    ]
  );

  const handleRetryAIPeriodAnalysis = useCallback(() => {
    if (!parsedSchedule || !parsedSchedule.isValid) return;
    const currentFyEnd = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
    activeFyEndRef.current = currentFyEnd;
    void runAutoAIPeriodAnalysis(parsedSchedule, currentFyEnd, scheduleVersionRef.current);
  }, [parsedSchedule, companyProfile.financialYearEnd, runAutoAIPeriodAnalysis]);

  // Handler: Implement Uploaded Repayment Schedule & Optimize Financial Statements
  const handleImplementRepaymentSchedule = (options: {
    autoIncludeScheduleYears: boolean;
    alignHistoricalScale: boolean;
    alignCustomHistoricalToSchedule?: boolean;
  }) => {
    const normalizedOptions = {
      autoIncludeScheduleYears: options.autoIncludeScheduleYears,
      alignHistoricalScale: options.alignHistoricalScale,
      alignCustomHistoricalToSchedule: Boolean(options.alignCustomHistoricalToSchedule),
    };
    setScheduleImplOptions(normalizedOptions);
    if (!parsedSchedule || !parsedSchedule.isValid) return;
    setAiLoanAdjustmentResult(null);
    setAiLoanAdjustmentStatus(null);
    setAiLoanAdjustmentSuccess(null);
    setAiLoanAdjustmentError(null);
    applyRepaymentScheduleToModel(parsedSchedule, normalizedOptions, undefined, true);
  };

  const aiLoanAdjustmentCacheRef = useRef<Map<string, AILoanAdjustmentResult>>(new Map());
  const aiLoanAdjustmentInFlightRef = useRef<Map<string, Promise<AILoanAdjustmentResult>>>(new Map());

  const executeLoanAdjustmentFetchWithStream = async (
    payloadBody: string,
    onStatus: (msg: string) => void
  ): Promise<AILoanAdjustmentResult> => {
    const attemptFetch = async (): Promise<AILoanAdjustmentResult> => {
      const controller = new AbortController();
      const timeoutId = window.setTimeout(() => controller.abort(), 65_000);
      try {
        const resp = await fetch('/api/loan-adjustment/calculate?stream=1', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Accept: 'text/event-stream',
          },
          body: payloadBody,
          signal: controller.signal,
        });

        const contentType = resp.headers.get('content-type') || '';
        if (contentType.includes('text/event-stream') && resp.body) {
          const reader = resp.body.getReader();
          const decoder = new TextDecoder();
          let buffer = '';
          let finalResult: AILoanAdjustmentResult | null = null;
          let streamError: string | null = null;

          while (true) {
            const { done, value } = await reader.read();
            if (done) break;
            buffer += decoder.decode(value, { stream: true }).replace(/\r\n/g, '\n');
            let sepIdx = buffer.indexOf('\n\n');
            while (sepIdx !== -1) {
              const rawEvent = buffer.slice(0, sepIdx);
              buffer = buffer.slice(sepIdx + 2);
              const dataLines = rawEvent
                .split('\n')
                .filter(line => line.startsWith('data:'))
                .map(line => line.slice(5).trim());
              if (dataLines.length > 0) {
                try {
                  const evt = JSON.parse(dataLines.join('\n')) as {
                    type?: string;
                    message?: string;
                    data?: AILoanAdjustmentResult;
                    error?: string;
                  };
                  if (evt.type === 'status' && evt.message) {
                    onStatus(evt.message);
                  } else if (evt.type === 'result' && evt.data) {
                    finalResult = evt.data;
                  } else if (evt.type === 'error') {
                    streamError = evt.error || 'AI-Based Loan Adjustment failed.';
                  }
                } catch {
                  // Ignore heartbeat / partial frame lines
                }
              }
              sepIdx = buffer.indexOf('\n\n');
            }
          }

          if (streamError) {
            throw new Error(streamError);
          }
          if (!finalResult || !Array.isArray(finalResult.years)) {
            throw new Error('Incomplete response received from AI service. Click Retry to recalculate cleanly — all your inputs are preserved.');
          }
          return finalResult;
        }

        const resJson = (await resp.json().catch(() => ({}))) as AILoanAdjustmentResult & { error?: string };
        if (!resp.ok || !Array.isArray(resJson.years)) {
          const err = new Error(resJson.error || `AI Loan Adjustment failed (HTTP ${resp.status}).`) as Error & { status?: number };
          err.status = resp.status;
          throw err;
        }
        return resJson;
      } finally {
        window.clearTimeout(timeoutId);
      }
    };

    try {
      return await attemptFetch();
    } catch (firstErr) {
      const errObj = firstErr as Error & { status?: number; name?: string };
      const msg = (errObj?.message || '').toLowerCase();
      const isTransientClientTransport =
        errObj?.name === 'AbortError' ||
        errObj?.status === 502 ||
        errObj?.status === 504 ||
        msg.includes('failed to fetch') ||
        msg.includes('network') ||
        msg.includes('load failed');
      if (isTransientClientTransport) {
        onStatus('Temporary connection interruption — reconnecting to AI calculation service...');
        await new Promise(resolve => window.setTimeout(resolve, 900));
        return await attemptFetch();
      }
      throw firstErr;
    }
  };

  // Handler: Implement AI-Based Loan Adjustment (User-Controlled Resilient Server AI + Deterministic IFRS 9 Verification)
  const handleImplementAILoanAdjustment = useCallback(
    async (options: { autoIncludeScheduleYears: boolean; alignHistoricalScale: boolean }) => {
      if (!parsedSchedule || !parsedSchedule.isValid || aiLoanAdjustmentActiveRef.current) return;
      const versionAtStart = scheduleVersionRef.current;
      aiLoanAdjustmentActiveRef.current = true;
      setIsAILoanAdjustmentRunning(true);
      setAiLoanAdjustmentError(null);
      setAiLoanAdjustmentSuccess(null);
      setAiLoanAdjustmentStatus('Preparing Repayment Schedule timeline and checking cache...');
      try {
        const payload = buildAILoanAdjustmentRequestPayload({
          schedule: parsedSchedule,
          allYearsInputs,
          financialYearEnd: companyProfile.financialYearEnd,
          assumptions,
          verificationOverrides: loanVerificationOverrides,
          autoIncludeScheduleYears: options.autoIncludeScheduleYears,
        });

        const payloadBody = JSON.stringify(payload);
        let data = aiLoanAdjustmentCacheRef.current.get(payloadBody);
        if (data) {
          setAiLoanAdjustmentStatus('Validating cached verified loan adjustment across financial statements...');
        } else {
          let pending = aiLoanAdjustmentInFlightRef.current.get(payloadBody);
          if (!pending) {
            pending = executeLoanAdjustmentFetchWithStream(payloadBody, (statusMsg) => {
              if (scheduleVersionRef.current === versionAtStart) {
                setAiLoanAdjustmentStatus(statusMsg);
              }
            }).finally(() => {
              aiLoanAdjustmentInFlightRef.current.delete(payloadBody);
            });
            aiLoanAdjustmentInFlightRef.current.set(payloadBody, pending);
          }
          data = await pending;
          if (aiLoanAdjustmentCacheRef.current.size >= 16) {
            const oldestKey = aiLoanAdjustmentCacheRef.current.keys().next().value;
            if (oldestKey) aiLoanAdjustmentCacheRef.current.delete(oldestKey);
          }
          aiLoanAdjustmentCacheRef.current.set(payloadBody, data);
        }

        if (scheduleVersionRef.current !== versionAtStart) {
          return;
        }

        const appliedPlan: AILoanAdjustmentResult = {
          ...data,
          appliedAt: new Date().toISOString(),
        };

        setAiLoanAdjustmentStatus('Applying adjusted Long-Term Loan & Finance Cost and verifying Balance Sheet & Cash Flow integrity...');

        const res = applyAIBasedLoanAdjustmentToModel({
          aiPlan: appliedPlan,
          schedule: parsedSchedule,
          historicalYearsStore: unlockYearDataRecord(historicalYearsStore),
          customProjectedOverrides: unlockYearDataRecord(customProjectedOverrides),
          assumptions,
          autoIncludeScheduleYears: options.autoIncludeScheduleYears,
          alignHistoricalScale: options.alignHistoricalScale,
          verificationOverrides: loanVerificationOverrides,
          financialYearEnd: companyProfile.financialYearEnd,
        });

        // Validate updated Balance Sheets, Cash Flows, and final projected LT Loan BEFORE committing state
        const histOrderedCheck = (res.assumptions.selectedHistoricalYears || [])
          .slice()
          .sort((a, b) => a - b)
          .map(y => res.historicalYearsStore[y])
          .filter(Boolean);
        const baseHistCheck = histOrderedCheck[histOrderedCheck.length - 1];
        const projFallbackCheck = baseHistCheck ? generateProjectedYears(baseHistCheck, res.assumptions) : [];
        const projOrderedCheck = (res.assumptions.selectedProjectedYears || [])
          .slice()
          .sort((a, b) => a - b)
          .map(y => res.customProjectedOverrides[y] || projFallbackCheck.find(p => p.year === y))
          .filter(Boolean) as YearDataInput[];
        const orderedCheck = [...histOrderedCheck, ...projOrderedCheck];

        if (orderedCheck.length === 0) {
          throw new Error('Loan adjustment validation failed: no active financial years remain after application.');
        }

        const coveredSet = new Set(res.coveredYears);
        const nextCheckOverrides: StatementCellOverrides = {};
        for (const [k, yrMap] of Object.entries(cellOverrides)) {
          const filteredMap: Record<number, number> = {};
          for (const [yrStr, val] of Object.entries(yrMap)) {
            if (!coveredSet.has(Number(yrStr))) {
              filteredMap[Number(yrStr)] = val;
            }
          }
          if (Object.keys(filteredMap).length > 0) {
            nextCheckOverrides[k] = filteredMap;
          }
        }
        const checkOpts = { statementConfig, cellOverrides: nextCheckOverrides };
        const checkFa = calculateScheduleOfFixedAssets(orderedCheck, checkOpts);
        const checkInc = calculateIncomeStatement(orderedCheck, checkFa, checkOpts);
        const checkCf = calculateCashFlowStatement(orderedCheck, checkInc, checkFa, checkOpts);
        const checkEq = calculateEquityStatement(orderedCheck, checkInc, checkOpts);
        const checkBs = calculateBalanceSheet(orderedCheck, checkEq, checkFa, checkCf, checkOpts, checkInc);

        const unbalancedYear = checkBs.find(b => Math.abs(b.balanceCheck) >= 0.05);
        if (unbalancedYear) {
          throw new Error(
            `Post-adjustment Balance Sheet validation detected an imbalance in FY ${unbalancedYear.year} (${unbalancedYear.balanceCheck.toFixed(2)}). Your previous statements remain untouched.`
          );
        }
        const unreconciledCf = checkCf.find(c => c.reconciliationStatus !== 'RECONCILED');
        if (unreconciledCf) {
          throw new Error(
            `Post-adjustment Cash Flow validation failed to reconcile in FY ${unreconciledCf.year}. Your previous statements remain untouched.`
          );
        }
        const finalProjBs = checkBs.filter(b => projOrderedCheck.some(p => p.year === b.year)).pop();
        if (finalProjBs && Math.abs(finalProjBs.longTermBorrowings) >= 0.01) {
          throw new Error(
            `Final projected FY ${finalProjBs.year} Long-Term Loan must be NIL (0), got ${finalProjBs.longTermBorrowings.toFixed(2)}. Your previous statements remain untouched.`
          );
        }

        if (!scheduleSnapshot) {
          const cloneObj = <T,>(v: T): T =>
            typeof structuredClone === 'function' ? structuredClone(v) : JSON.parse(JSON.stringify(v));
          setScheduleSnapshot({
            capturedAt: new Date().toISOString(),
            historicalYearsStore: cloneObj(historicalYearsStore),
            customProjectedOverrides: cloneObj(customProjectedOverrides),
            assumptions: cloneObj(assumptions),
            autoFillConfigs: cloneObj(autoFillConfigs),
            companyProfile: cloneObj(companyProfile),
            cellOverrides: cloneObj(cellOverrides),
          });
        }

        setHistoricalYearsStore(res.historicalYearsStore);
        setCustomProjectedOverrides(res.customProjectedOverrides);
        setAssumptions(res.assumptions);
        setInputMode('automatic');
        setAutoFillConfigs(prev => {
          const next = { ...prev };
          delete next.financeCost;
          delete next.repaymentOfBorrowings;
          return next;
        });
        clearCellOverridesForYears(res.coveredYears);
        setIsScheduleImplemented(true);
        setLastImplementationResult(res);
        setAiLoanAdjustmentResult(appliedPlan);

        const modelNote = appliedPlan.fallbackUsed
          ? `${appliedPlan.modelUsed} (automatic backup fallback)`
          : appliedPlan.modelUsed;
        const finalYrLabel = finalProjBs ? `FY ${finalProjBs.year}` : 'final projected year';
        setAiLoanAdjustmentSuccess(
          `AI-Based Loan Adjustment verified via ${modelNote} across ${appliedPlan.years.length} years: all Balance Sheets balance to 0.00, all Cash Flows reconcile cleanly, and Long-Term Loan in ${finalYrLabel} is NIL (0).`
        );
      } catch (err) {
        setAiLoanAdjustmentError(
          err instanceof Error
            ? err.message
            : 'Unable to complete AI-Based Loan Adjustment. All uploaded files and prior calculations are preserved.'
        );
      } finally {
        aiLoanAdjustmentActiveRef.current = false;
        setAiLoanAdjustmentStatus(null);
        setIsAILoanAdjustmentRunning(false);
      }
    },
    [
      parsedSchedule,
      allYearsInputs,
      companyProfile,
      assumptions,
      loanVerificationOverrides,
      scheduleSnapshot,
      historicalYearsStore,
      customProjectedOverrides,
      autoFillConfigs,
      cellOverrides,
      statementConfig,
      unlockYearDataRecord,
      clearCellOverridesForYears,
    ]
  );

  // Handler: Live Update of Historical Loan Movements, Verification Overrides & Authorized Additional Borrowings
  const handleUpdateLoanVerificationOverrides = useCallback(
    (nextOverrides: LoanUserVerificationOverrides) => {
      setLoanVerificationOverrides(nextOverrides);
      setAiLoanAdjustmentResult(null);
      setAiLoanAdjustmentSuccess(null);
      setAiLoanAdjustmentError(null);
      if (
        nextOverrides.applicableInterestRatePct !== undefined &&
        nextOverrides.applicableInterestRatePct !== assumptions.loanInterestRatePct
      ) {
        setAssumptions(prev => ({ ...prev, loanInterestRatePct: nextOverrides.applicableInterestRatePct }));
      }

      const histYearsSorted = activeHistoricalInputs.map(y => y.year).sort((a, b) => a - b);
      const histMovChanged =
        nextOverrides.historicalOpeningLoanYear1 !== loanVerificationOverrides.historicalOpeningLoanYear1 ||
        JSON.stringify(nextOverrides.historicalMovementsByYear || {}) !==
          JSON.stringify(loanVerificationOverrides.historicalMovementsByYear || {});

      const clearedYears = new Set<number>();

      if (histMovChanged && histYearsSorted.length > 0) {
        const updatedHist: Record<number, YearDataInput> = { ...historicalYearsStore };
        let runningOpening =
          nextOverrides.historicalOpeningLoanYear1 ??
          updatedHist[histYearsSorted[0]]?.loanOpeningBalance ??
          updatedHist[histYearsSorted[0]]?.longTermBorrowings ??
          0;

        for (let i = 0; i < histYearsSorted.length; i++) {
          const yr = histYearsSorted[i];
          const curr = updatedHist[yr] || activeHistoricalInputs[i];
          if (!curr) continue;
          const mov = nextOverrides.historicalMovementsByYear?.[yr];
          const addDisb = Math.max(
            0,
            mov?.actualAdditionalDisbursements ??
              curr.actualAdditionalDisbursements ??
              curr.financingProceedsBorrowings ??
              0
          );
          const repayAmt = Math.max(
            0,
            mov?.actualPrincipalRepayments ??
              curr.actualPrincipalRepayments ??
              curr.repaymentOfBorrowings ??
              0
          );
          const closingLt = Math.max(0, Math.round((runningOpening + addDisb - repayAmt + Number.EPSILON) * 100) / 100);

          const baseUpdated: YearDataInput = {
            ...curr,
            isProjected: false,
            loanOpeningBalance: i === 0 ? runningOpening : undefined,
            actualAdditionalDisbursements: addDisb,
            actualPrincipalRepayments: repayAmt,
            financingProceedsBorrowings: addDisb,
            repaymentOfBorrowings: curr.isScheduleLocked ? curr.repaymentOfBorrowings : repayAmt,
            financingRepaymentBorrowings: curr.isScheduleLocked ? curr.financingRepaymentBorrowings : -repayAmt,
            longTermBorrowings: closingLt,
            hasCustomLongTermBorrowings: true,
          };

          const prevObj = i > 0 ? updatedHist[histYearsSorted[i - 1]] : null;
          const synced = recalculateYearOnLoanOrRateChange(baseUpdated, prevObj, assumptions, {
            longTermBorrowings: closingLt,
            hasCustomLongTermBorrowings: true,
            loanRateOverridePct: assumptions.loanInterestRatePct ?? 15.5,
            recalculateFinanceCostFromDebt: !curr.isScheduleLocked,
          });
          updatedHist[yr] = {
            ...synced,
            isProjected: false,
            isScheduleDerivedLoanLedger: false,
            loanOpeningBalance: i === 0 ? runningOpening : undefined,
            actualAdditionalDisbursements: addDisb,
            actualPrincipalRepayments: repayAmt,
            financingProceedsBorrowings: addDisb,
            repaymentOfBorrowings: curr.isScheduleLocked ? curr.repaymentOfBorrowings : repayAmt,
            financingRepaymentBorrowings: curr.isScheduleLocked ? curr.financingRepaymentBorrowings : -repayAmt,
            cashFlowFromFinancing:
              Math.round(
                ((synced.financingProceedsShares || 0) +
                  addDisb -
                  (curr.isScheduleLocked ? curr.repaymentOfBorrowings : repayAmt) -
                  (synced.dividendsPaid || 0) +
                  Number.EPSILON) *
                  100
              ) / 100,
          };
          runningOpening = closingLt;
          clearedYears.add(yr);
        }
        setHistoricalYearsStore(updatedHist);
      }

      const authChanged =
        JSON.stringify(nextOverrides.authorizedAdditionalBorrowingsByYear || {}) !==
        JSON.stringify(loanVerificationOverrides.authorizedAdditionalBorrowingsByYear || {});

      if (authChanged) {
        const projSorted = generatedProjected.map(p => p.year).sort((a, b) => a - b);
        const nextProj: Record<number, YearDataInput> = { ...customProjectedOverrides };
        for (let i = 0; i < projSorted.length; i++) {
          const yr = projSorted[i];
          const prevAuth = loanVerificationOverrides.authorizedAdditionalBorrowingsByYear?.[yr] ?? 0;
          const newAuthRaw = nextOverrides.authorizedAdditionalBorrowingsByYear?.[yr];
          const newAuth = Math.max(0, newAuthRaw ?? 0);
          if (Math.abs(newAuth - prevAuth) < 0.005 && newAuthRaw === undefined) continue;

          const curr = nextProj[yr] || generatedProjected[i];
          if (!curr) continue;
          const prevLt = i === 0
            ? (activeHistoricalInputs[activeHistoricalInputs.length - 1]?.longTermBorrowings ?? 0)
            : (nextProj[projSorted[i - 1]]?.longTermBorrowings ?? generatedProjected[i - 1]?.longTermBorrowings ?? 0);
          const repayAmt = curr.repaymentOfBorrowings || 0;
          const nextClosingLt = Math.max(0, Math.round((prevLt + newAuth - repayAmt + Number.EPSILON) * 100) / 100);
          nextProj[yr] = {
            ...curr,
            authorizedAdditionalBorrowings: newAuth,
            financingProceedsBorrowings: newAuth,
            longTermBorrowings: nextClosingLt,
            hasCustomLongTermBorrowings: true,
            cashFlowFromFinancing:
              Math.round(
                ((curr.financingProceedsShares || 0) + newAuth - repayAmt - (curr.dividendsPaid || 0) + Number.EPSILON) *
                  100
              ) / 100,
          };
          clearedYears.add(yr);
        }
        setCustomProjectedOverrides(nextProj);
      }

      if (clearedYears.size > 0) {
        const overrideKeys = [
          'bs_longTermBorrowings',
          'cf_financingProceedsBorrowings',
          'cf_repaymentOfBorrowings',
          'cf_financingRepaymentBorrowings',
        ];
        setCellOverrides(prev => {
          let changed = false;
          const copy = { ...prev };
          for (const k of overrideKeys) {
            if (!copy[k]) continue;
            const yrCopy = { ...copy[k] };
            for (const cy of clearedYears) {
              if (yrCopy[cy] !== undefined) {
                delete yrCopy[cy];
                changed = true;
              }
            }
            if (Object.keys(yrCopy).length === 0) delete copy[k];
            else copy[k] = yrCopy;
          }
          return changed ? copy : prev;
        });
      }

      if (
        parsedSchedule &&
        nextOverrides.includePreEffectiveRows !== undefined &&
        nextOverrides.includePreEffectiveRows !== Boolean(parsedSchedule.includePreEffectiveRows)
      ) {
        scheduleVersionRef.current += 1;
        const versionAtToggle = scheduleVersionRef.current;
        const currentFyEnd = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
        activeFyEndRef.current = currentFyEnd;
        const modelYears = allYearsInputs.map(y => y.year);
        const rebuilt = applyScheduleMetadataCorrections(
          parsedSchedule,
          nextOverrides,
          currentFyEnd,
          modelYears
        );
        setParsedSchedule(rebuilt);
        if (rebuilt.isValid) {
          void runAutoAIPeriodAnalysis(rebuilt, currentFyEnd, versionAtToggle);
        }
        if (isScheduleImplemented && rebuilt.isValid) {
          const res = implementRepaymentScheduleIntoModel({
            schedule: rebuilt,
            historicalYearsStore: unlockYearDataRecord(historicalYearsStore),
            customProjectedOverrides: unlockYearDataRecord(customProjectedOverrides),
            assumptions,
            autoIncludeScheduleYears: scheduleImplOptions.autoIncludeScheduleYears,
            alignHistoricalScale: scheduleImplOptions.alignHistoricalScale,
            alignCustomHistoricalToSchedule: scheduleImplOptions.alignCustomHistoricalToSchedule,
            verificationOverrides: nextOverrides,
            financialYearEnd: currentFyEnd,
          });
          setHistoricalYearsStore(res.historicalYearsStore);
          setCustomProjectedOverrides(res.customProjectedOverrides);
          setAssumptions(res.assumptions);
          setLastImplementationResult(res);
        }
      }
    },
    [
      loanVerificationOverrides,
      activeHistoricalInputs,
      historicalYearsStore,
      assumptions,
      generatedProjected,
      customProjectedOverrides,
      parsedSchedule,
      allYearsInputs,
      companyProfile.financialYearEnd,
      isScheduleImplemented,
      scheduleImplOptions,
      unlockYearDataRecord,
      runAutoAIPeriodAnalysis,
    ]
  );

  const handleApplyScheduleMetadataCorrections = useCallback(
    (corrections: LoanUserVerificationOverrides) => {
      scheduleVersionRef.current += 1;
      const versionAtCorrection = scheduleVersionRef.current;
      const nextOverrides: LoanUserVerificationOverrides = {
        ...loanVerificationOverrides,
        ...corrections,
      };
      setLoanVerificationOverrides(nextOverrides);
      setAiLoanAdjustmentResult(null);
      setAiLoanAdjustmentStatus(null);
      setAiLoanAdjustmentSuccess(null);
      setAiLoanAdjustmentError(null);
      if (!parsedSchedule) return;
      const currentFyEnd = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
      activeFyEndRef.current = currentFyEnd;
      const modelYears = allYearsInputs.map(y => y.year);
      const updatedSchedule = applyScheduleMetadataCorrections(
        parsedSchedule,
        nextOverrides,
        currentFyEnd,
        modelYears
      );
      setParsedSchedule(updatedSchedule);
      if (updatedSchedule.isValid) {
        applyRepaymentScheduleToModel(
          updatedSchedule,
          scheduleImplOptions,
          { verificationOverrides: nextOverrides },
          false
        );
        void runAutoAIPeriodAnalysis(updatedSchedule, currentFyEnd, versionAtCorrection);
      }
    },
    [
      loanVerificationOverrides,
      parsedSchedule,
      allYearsInputs,
      companyProfile.financialYearEnd,
      scheduleImplOptions,
      applyRepaymentScheduleToModel,
      runAutoAIPeriodAnalysis,
    ]
  );

  // Handler: Revert to Pre-Schedule Snapshot
  const handleRevertScheduleSnapshot = () => {
    if (!scheduleSnapshot) return;
    scheduleVersionRef.current += 1;
    if (periodAnalysisAbortRef.current) {
      periodAnalysisAbortRef.current.abort();
      periodAnalysisAbortRef.current = null;
    }
    setHistoricalYearsStore(scheduleSnapshot.historicalYearsStore);
    setCustomProjectedOverrides(scheduleSnapshot.customProjectedOverrides);
    setAssumptions(scheduleSnapshot.assumptions);
    setAutoFillConfigs(scheduleSnapshot.autoFillConfigs);
    setCompanyProfile(prev => ({
      ...scheduleSnapshot.companyProfile,
      financialYearEnd: prev.financialYearEnd,
    }));
    setCellOverrides(scheduleSnapshot.cellOverrides);
    setLoanVerificationOverrides({});
    setScheduleSnapshot(null);
    setIsScheduleImplemented(false);
    setLastImplementationResult(null);
    setAiLoanAdjustmentResult(null);
    setAiLoanAdjustmentStatus(null);
    setAiLoanAdjustmentSuccess(null);
    setAiLoanAdjustmentError(null);
    setIsAIPeriodAnalysisRunning(false);
    setAiPeriodAnalysisStatus(null);
    setAiPeriodAnalysisError(null);
  };

  // Handler: Explicitly Unlock Schedule Protection for a Single Financial Year
  const handleUnlockScheduleYear = (year: number) => {
    const target = allYearsInputs.find(y => y.year === year);
    if (!target) return;
    const unlocked: YearDataInput = {
      ...target,
      isScheduleLocked: false,
      schedulePrincipalLocked: undefined,
      scheduleFinanceCostLocked: undefined,
    };
    if (!target.isProjected) {
      setHistoricalYearsStore(prev => ({ ...prev, [year]: { ...unlocked, isProjected: false } }));
    } else {
      setCustomProjectedOverrides(prev => ({ ...prev, [year]: unlocked }));
    }
  };

  const handleJumpToRepaymentSchedule = () => {
    setOpenScheduleStudio(true);
    setActiveTab('data-entry');
  };

  const handleJumpToExcelUpload = () => {
    setOpenExcelUploadStudio(true);
    setActiveTab('data-entry');
  };

  const handleApplyUploadedExcelWorkbook = async (params: {
    parsedWorkbook: UploadedExcelParsedWorkbook;
    yearSelections: YearSelectionDecision[];
    periodSyncMode: ExcelPeriodSyncMode;
    metadataFlags: MetadataApplyFlags;
  }) => {
    const aiReportResult = await generateFinancialReportsFromUploadViaAI({
      ...params,
      currentCompanyProfile: companyProfile,
      currentAssumptions: assumptions,
    });

    if (!excelUploadSnapshot) {
      setExcelUploadSnapshot({
        capturedAt: new Date().toISOString(),
        historicalYearsStore: JSON.parse(JSON.stringify(historicalYearsStore)),
        customProjectedOverrides: JSON.parse(JSON.stringify(customProjectedOverrides)),
        assumptions: JSON.parse(JSON.stringify(assumptions)),
        cellOverrides: JSON.parse(JSON.stringify(cellOverrides)),
        labelOverrides: JSON.parse(JSON.stringify(labelOverrides)),
        statementConfig: JSON.parse(JSON.stringify(statementConfig)),
        companyProfile: JSON.parse(JSON.stringify(companyProfile)),
        inputMode,
        noteEdits: JSON.parse(JSON.stringify(noteEdits)),
      });
    }

    const result = applyUploadedFinancialStatementsToModel({
      ...params,
      currentCompanyProfile: companyProfile,
      currentAssumptions: assumptions,
      currentHistoricalYearsStore: historicalYearsStore,
      currentCustomProjectedOverrides: customProjectedOverrides,
      currentCellOverrides: cellOverrides,
      currentStatementConfig: statementConfig,
      aiReportResult,
    });

    activeFyEndRef.current = normalizeFinancialYearEnd(result.nextCompanyProfile.financialYearEnd);
    setCompanyProfile(result.nextCompanyProfile);
    setAssumptions(result.nextAssumptions);
    setHistoricalYearsStore(result.nextHistoricalYearsStore);
    setCustomProjectedOverrides(result.nextCustomProjectedOverrides);
    setCellOverrides(result.nextCellOverrides);
    setStatementConfig(result.nextStatementConfig);
    setAutoFillConfigs({});
    setInputMode('manual');
    setIsExcelStatementsApplied(true);
    setAiExcelReportResult(aiReportResult);

    if (
      aiReportResult.noteNarratives.note1CorporateInfo ||
      aiReportResult.noteNarratives.note2BasisOfPreparation
    ) {
      setNoteEdits(prev => {
        const next = { ...prev };
        if (aiReportResult.noteNarratives.note1CorporateInfo) {
          next[1] = { ...(next[1] || {}), textDescription: aiReportResult.noteNarratives.note1CorporateInfo };
        }
        if (aiReportResult.noteNarratives.note2BasisOfPreparation) {
          next[2] = { ...(next[2] || {}), textDescription: aiReportResult.noteNarratives.note2BasisOfPreparation };
        }
        return next;
      });
    }

    if (
      aiReportResult.recommendedFormatMode === 'previous_format' ||
      aiReportResult.recommendedFormatMode === 'projected_format' ||
      aiReportResult.recommendedFormatMode === 'section76'
    ) {
      setFormatMode(aiReportResult.recommendedFormatMode);
    }

    setActiveTab('statements');
    if (typeof window !== 'undefined') {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  };

  const handleRevertExcelSnapshot = () => {
    if (!excelUploadSnapshot) return;
    activeFyEndRef.current = normalizeFinancialYearEnd(excelUploadSnapshot.companyProfile.financialYearEnd);
    setCompanyProfile(excelUploadSnapshot.companyProfile);
    setAssumptions(excelUploadSnapshot.assumptions);
    setHistoricalYearsStore(excelUploadSnapshot.historicalYearsStore);
    setCustomProjectedOverrides(excelUploadSnapshot.customProjectedOverrides);
    setCellOverrides(excelUploadSnapshot.cellOverrides);
    setLabelOverrides(excelUploadSnapshot.labelOverrides);
    setStatementConfig(excelUploadSnapshot.statementConfig);
    setInputMode(excelUploadSnapshot.inputMode);
    if (excelUploadSnapshot.noteEdits) {
      setNoteEdits(excelUploadSnapshot.noteEdits);
    }
    setExcelUploadSnapshot(null);
    setIsExcelStatementsApplied(false);
    setAiExcelReportResult(null);
  };

  // Handler: Reset custom projected overrides and generate automatic interconnected projection (keeping any uploaded schedule linked)
  const handleGenerateAutomaticProjections = () => {
    if (isScheduleImplemented && parsedSchedule?.isValid) {
      applyRepaymentScheduleToModel(parsedSchedule, scheduleImplOptions, {
        customProjectedOverrides: {},
      });
      return;
    }
    setCustomProjectedOverrides({});
    setAiProjLoanPreview(null);
    setAppliedAILoanPlanInfo(null);
    setInputMode('automatic');
  };

  // Handlers: Projected Long-Term Loan Gradual Amortization, AI Recommendation & Undo
  const handleApplyGradualLoanAmortization = useCallback(
    (
      customRepaymentsByYear?: Record<number, number>,
      aiMeta?: {
        modelUsed?: string;
        fallbackUsed?: boolean;
        methodologySummary?: string;
        rationalesByYear: Record<number, string>;
      }
    ) => {
      const clone = <T,>(v: T): T =>
        typeof structuredClone === 'function' ? structuredClone(v) : JSON.parse(JSON.stringify(v));
      setProjLoanUndoSnapshot({
        customProjectedOverrides: clone(customProjectedOverrides),
        cellOverrides: clone(cellOverrides),
      });

      const applied = applyProjectedLoanAmortizationToYears({
        allYearsInputs,
        assumptions,
        protectedUserInputs,
        customRepaymentsByYear,
      });

      setCustomProjectedOverrides(prev => {
        const next = { ...prev };
        for (const [yrStr, yrObj] of Object.entries(applied.customProjectedOverridesPatch)) {
          const yr = Number(yrStr);
          if (applied.changedYears.includes(yr) || next[yr]) {
            next[yr] = yrObj;
          }
        }
        return next;
      });

      if (applied.changedYears.length > 0) {
        const changedSet = new Set(applied.changedYears);
        const loanCellKeys = [
          'bs_longTermBorrowings',
          'cf_repaymentOfBorrowings',
          'cf_financingRepaymentBorrowings',
          'income_financeCost',
          'cf_adjFinanceCost',
          'cf_financeCostPaid',
        ];
        setCellOverrides(prev => {
          let didChange = false;
          const next: StatementCellOverrides = {};
          for (const [k, yrMap] of Object.entries(prev)) {
            if (!loanCellKeys.includes(k)) {
              next[k] = yrMap;
              continue;
            }
            const copy = { ...yrMap };
            for (const yr of changedSet) {
              if (copy[yr] !== undefined) {
                delete copy[yr];
                didChange = true;
              }
            }
            if (Object.keys(copy).length > 0) next[k] = copy;
          }
          return didChange ? next : prev;
        });
      }

      if (aiMeta) {
        setAppliedAILoanPlanInfo(aiMeta);
        setAiProjLoanPreview(null);
      } else {
        setAppliedAILoanPlanInfo(null);
      }
    },
    [allYearsInputs, assumptions, protectedUserInputs, customProjectedOverrides, cellOverrides]
  );

  const handleRecommendProjectedLoanWithAI = useCallback(async () => {
    setIsRecommendingProjLoanAI(true);
    setAiProjLoanError(null);
    try {
      const plan = await recommendProjectedLoanRepaymentViaAI({
        allYearsInputs,
        assumptions,
        companyProfile,
        statementConfig,
        cellOverrides,
        protectedUserInputs,
      });
      setAiProjLoanPreview(plan);
    } catch (err) {
      setAiProjLoanError(
        err instanceof Error
          ? err.message
          : 'AI projected loan repayment schedule recommendation failed.'
      );
    } finally {
      setIsRecommendingProjLoanAI(false);
    }
  }, [
    allYearsInputs,
    assumptions,
    companyProfile,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
  ]);

  const handleApplyAIProjectedLoanRecommendation = useCallback(() => {
    if (!aiProjLoanPreview) return;
    const customRepaymentsByYear: Record<number, number> = {};
    const rationalesByYear: Record<number, string> = {};
    for (const row of aiProjLoanPreview.years) {
      customRepaymentsByYear[row.year] = row.scheduledOrPlannedLtRepayment;
      if (row.rationale) rationalesByYear[row.year] = row.rationale;
    }
    handleApplyGradualLoanAmortization(customRepaymentsByYear, {
      modelUsed: aiProjLoanPreview.modelUsed,
      fallbackUsed: aiProjLoanPreview.fallbackUsed,
      methodologySummary: aiProjLoanPreview.methodologySummary,
      rationalesByYear,
    });
  }, [aiProjLoanPreview, handleApplyGradualLoanAmortization]);

  const handleUndoProjLoanAmortization = useCallback(() => {
    if (!projLoanUndoSnapshot) return;
    setCustomProjectedOverrides(projLoanUndoSnapshot.customProjectedOverrides);
    setCellOverrides(projLoanUndoSnapshot.cellOverrides);
    setProjLoanUndoSnapshot(null);
    setAppliedAILoanPlanInfo(null);
  }, [projLoanUndoSnapshot]);

  // Handler: Direct inline editing of ANY statement cell value (with Protected Input Tracking & Interconnected Cascade)
  const handleUpdateStatementValue = (statement: string, field: string, year: number, val: number) => {
    const yearObj = allYearsInputs.find(y => y.year === year);

    // Custom statement item value edit (id passed as field when statement === 'custom' or field starts with 'custom_')
    if (statement === 'custom' || field.startsWith('custom_')) {
      const targetId = field;
      const targetItem = statementConfig.find(i => i.id === targetId);
      const nextConfig = statementConfig.map(item =>
        item.id === targetId
          ? {
              ...item,
              customValues: {
                ...(item.customValues || {}),
                [year]: item.sign === 'negative' ? Math.abs(val) : val,
              },
            }
          : item
      );
      setStatementConfig(nextConfig);
      const nextProt = registerProtectedInput(protectedUserInputs, {
        key: buildProtectedCustomKey(targetId, year),
        year,
        statement: (targetItem?.statement || 'config') as ProtectedUserInputEntry['statement'],
        field: targetId,
        label: targetItem?.label || targetId,
        value: val,
        source: 'custom_item',
      });
      setProtectedUserInputs(nextProt);
      if (autoCascadeEnabled) {
        const cascade = applyAutomaticInterconnectedCascade({
          allYearsInputs,
          historicalYearsStore,
          customProjectedOverrides,
          assumptions,
          cellOverrides,
          statementConfig: nextConfig,
          protectedUserInputs: nextProt,
          editedStatement: 'custom',
          editedField: targetId,
          editedYear: year,
        });
        setCellOverrides(cascade.cellOverrides);
        appendChangeEvent({
          action: 'edit',
          statement: targetItem?.statement || 'custom',
          field: targetId,
          label: targetItem?.label || targetId,
          year,
          newValue: val,
          autoCascadedCount: cascade.cascadedSummary.length,
          autoCascadedSummary: cascade.cascadedSummary,
        });
      }
      return;
    }

    const fieldMapping: Record<string, keyof YearDataInput> = {
      revenue: 'salesRevenue',
      salesRevenue: 'salesRevenue',
      financeCost: 'financeCost',
      adjFinanceCost: 'financeCost',
      netProfit: 'netProfit',
      netProfitForYear: 'netProfit',
      cashFlowFromFinancing: 'cashFlowFromFinancing',
      directlyEnteredFinancingCashFlow: 'cashFlowFromFinancing',
      repaymentOfBorrowings: 'repaymentOfBorrowings',
      financingRepaymentBorrowings: 'repaymentOfBorrowings',
      financingProceedsBorrowings: 'financingProceedsBorrowings',
      financingProceedsShares: 'financingProceedsShares',
      shareCapitalIssued: 'financingProceedsShares',
      closingInventory: 'closingInventory',
      tradeReceivables: 'tradeReceivables',
      otherReceivables: 'otherReceivables',
      otherCurrentAssets: 'otherCurrentAssets',
      intangibleAssets: 'intangibleAssets',
      tradePayables: 'tradePayables',
      otherPayables: 'otherPayables',
      shortTermBorrowings: 'shortTermBorrowings',
      longTermBorrowings: 'longTermBorrowings',
      shareCapital: 'shareCapital',
      dividendsPaid: 'dividendsPaid',
    };

    const targetField = fieldMapping[field];
    const firstProjYear = generatedProjected[0]?.year;

    // Restrict unauthorized fresh Loan Received / Proceeds from Borrowings in the first projected year (existing loan rescheduling)
    const hasAuthorizedOverride = (loanVerificationOverrides.authorizedAdditionalBorrowingsByYear?.[year] ?? 0) > 0;
    if (targetField === 'financingProceedsBorrowings' && firstProjYear !== undefined && year === firstProjYear && val !== 0 && !hasAuthorizedOverride) {
      return;
    }

    // Check Repayment Schedule lock BEFORE modifying state
    if (
      yearObj?.isScheduleLocked &&
      (targetField === 'repaymentOfBorrowings' || targetField === 'financeCost' || field === 'financeCostPaid')
    ) {
      return;
    }

    const key = `${statement}_${field}`;
    const cellProtKey = buildProtectedCellKey(statement, field, year);
    const stmtDomain: ProtectedUserInputEntry['statement'] =
      statement === 'bs'
        ? 'balanceSheet'
        : statement === 'cf'
        ? 'cashFlow'
        : statement === 'eq'
        ? 'equity'
        : statement === 'fa'
        ? 'fixedAssets'
        : 'income';

    if (targetField && yearObj) {
      setProtectedUserInputs(prev => {
        let next = registerProtectedInput(prev, {
          key: buildProtectedDriverKey(year, String(targetField)),
          year,
          statement: 'driver',
          field: String(targetField),
          label: `${stmtDomain}: ${field}`,
          value: val,
          source: 'statement_cell',
        });
        next = registerProtectedInput(next, {
          key: cellProtKey,
          year,
          statement: stmtDomain,
          field,
          label: `${stmtDomain}: ${field}`,
          value: val,
          source: 'statement_cell',
        });
        return next;
      });

      if (targetField === 'longTermBorrowings' || targetField === 'shortTermBorrowings') {
        const yIdx = allYearsInputs.findIndex(y => y.year === year);
        const prevY = yIdx > 0 ? allYearsInputs[yIdx - 1] : null;
        const cleanVal = Math.max(0, val);
        const updatedYear = recalculateYearOnLoanOrRateChange(yearObj, prevY, assumptions, {
          ...(targetField === 'longTermBorrowings'
            ? { longTermBorrowings: cleanVal, hasCustomLongTermBorrowings: true }
            : { shortTermBorrowings: cleanVal, hasCustomShortTermBorrowings: true }),
          loanRateOverridePct: assumptions.loanInterestRatePct ?? 15.5,
          recalculateFinanceCostFromDebt: !yearObj.isScheduleLocked,
        });
        handleUpdateYearData(updatedYear);
        return;
      }

      const updatedYear: YearDataInput = {
        ...yearObj,
        [targetField]: field === 'dividendsPaid' ? Math.abs(val) : val,
      };

      if (targetField === 'repaymentOfBorrowings') {
        const absVal = Math.abs(val);
        const diff = absVal - (yearObj.repaymentOfBorrowings || 0);
        const effectiveBorrowProceeds =
          firstProjYear !== undefined && year === firstProjYear ? 0 : (updatedYear.financingProceedsBorrowings || 0);
        updatedYear.repaymentOfBorrowings = absVal;
        updatedYear.financingRepaymentBorrowings = -absVal;
        updatedYear.financingProceedsBorrowings = effectiveBorrowProceeds;
        updatedYear.cashFlowFromFinancing =
          (updatedYear.financingProceedsShares || 0) +
          effectiveBorrowProceeds -
          absVal -
          updatedYear.dividendsPaid;
        updatedYear.longTermBorrowings = Math.max(0, (yearObj.longTermBorrowings || 0) - diff);
        updatedYear.cashAndEquivalentsBS = Math.max(0, (yearObj.cashAndEquivalentsBS || 0) - diff);
        const totalDebtAfterRepay = updatedYear.longTermBorrowings + updatedYear.shortTermBorrowings;
        const activeRate = Math.max(0, (assumptions.loanInterestRatePct ?? 15.5) / 100);
        updatedYear.financeCost = totalDebtAfterRepay > 0 && activeRate > 0
          ? Math.max(0, Math.round(totalDebtAfterRepay * activeRate))
          : 0;
      }

      handleUpdateYearData(updatedYear);
      return;
    }

    // Derived / statement-only fields (costOfSales, operatingExpenses, depreciationExpense, interestIncome, taxExpense, subtotals, cf adjustments, working capital deltas, eq opening/OCI, bs cash override, etc.)
    const nextProt = registerProtectedInput(protectedUserInputs, {
      key: cellProtKey,
      year,
      statement: stmtDomain,
      field,
      label: `${stmtDomain}: ${field}`,
      value: val,
      source: 'statement_cell',
    });
    setProtectedUserInputs(nextProt);

    const baseOverrides: StatementCellOverrides = {
      ...cellOverrides,
      [key]: {
        ...(cellOverrides[key] || {}),
        [year]: val,
      },
    };

    if (autoCascadeEnabled) {
      const cascade = applyAutomaticInterconnectedCascade({
        allYearsInputs,
        historicalYearsStore,
        customProjectedOverrides,
        assumptions,
        cellOverrides: baseOverrides,
        statementConfig,
        protectedUserInputs: nextProt,
        editedStatement: statement,
        editedField: field,
        editedYear: year,
      });
      setCellOverrides(cascade.cellOverrides);
      appendChangeEvent({
        action: 'edit',
        statement: stmtDomain,
        field,
        label: field,
        year,
        previousValue: cellOverrides[key]?.[year],
        newValue: val,
        autoCascadedCount: cascade.cascadedSummary.length,
        autoCascadedSummary: cascade.cascadedSummary,
      });
    } else {
      setCellOverrides(baseOverrides);
    }
  };

  // Handler: Direct inline editing of Fixed Assets category cells
  const handleUpdateFixedAssetsCategory = (
    year: number,
    categoryIndex: number,
    field: string,
    value: number
  ) => {
    const key = `fa_${categoryIndex}_${field}`;
    const protKey = buildProtectedFAKey(year, categoryIndex, field);
    const nextProt = registerProtectedInput(protectedUserInputs, {
      key: protKey,
      year,
      statement: 'fixedAssets',
      field: `${categoryIndex}_${field}`,
      label: `FA Class ${categoryIndex + 1} (${field})`,
      value,
      source: 'fixed_asset_cell',
    });
    setProtectedUserInputs(nextProt);

    const baseOverrides: StatementCellOverrides = {
      ...cellOverrides,
      [key]: {
        ...(cellOverrides[key] || {}),
        [year]: value,
      },
    };

    if (autoCascadeEnabled) {
      const cascade = applyAutomaticInterconnectedCascade({
        allYearsInputs,
        historicalYearsStore,
        customProjectedOverrides,
        assumptions,
        cellOverrides: baseOverrides,
        statementConfig,
        protectedUserInputs: nextProt,
        editedStatement: 'fixedAssets',
        editedField: `${categoryIndex}_${field}`,
        editedYear: year,
      });
      setCellOverrides(cascade.cellOverrides);
      appendChangeEvent({
        action: 'edit',
        statement: 'fixedAssets',
        field: `${categoryIndex}_${field}`,
        label: `Fixed Asset ${field}`,
        year,
        previousValue: cellOverrides[key]?.[year],
        newValue: value,
        autoCascadedCount: cascade.cascadedSummary.length,
        autoCascadedSummary: cascade.cascadedSummary,
      });
    } else {
      setCellOverrides(baseOverrides);
    }
  };

  // Handler: Direct inline editing of ANY statement item label (syncs with statementConfig)
  const handleUpdateStatementLabel = (statement: string, field: string, newLabel: string) => {
    if (statement === 'custom') {
      setStatementConfig(prev =>
        prev.map(item => (item.id === field ? { ...item, label: newLabel } : item))
      );
      return;
    }

    setLabelOverrides(prev => ({
      ...prev,
      [`${statement}_${field}`]: newLabel,
    }));

    const matchedCfgId = Object.entries(STATEMENT_CONFIG_TO_OVERRIDE_KEY).find(
      ([, v]) => v.stmt === statement && v.field === field
    )?.[0];
    if (matchedCfgId) {
      setStatementConfig(prev =>
        prev.map(item => (item.id === matchedCfgId ? { ...item, label: newLabel } : item))
      );
    } else if (statement === 'fa') {
      const idxNum = Number(field);
      const faCfgId = Number.isInteger(idxNum) ? FIXED_ASSET_CATEGORY_CONFIG_IDS[idxNum] : undefined;
      if (faCfgId) {
        setStatementConfig(prev =>
          prev.map(item => (item.id === faCfgId ? { ...item, label: newLabel } : item))
        );
      }
    }
  };

  // Handler: Update statementConfig, track omissions/additions, cascade unprotected pairs, and sync customized labels
  const handleUpdateStatementConfig = (nextConfig: StatementConfigItem[]) => {
    const prevById = new Map(statementConfig.map(i => [i.id, i]));
    let nextProt = { ...protectedUserInputs };
    let changedVisItem: StatementConfigItem | null = null;
    let changedAction: ReconciliationChangeEvent['action'] | null = null;

    for (const item of nextConfig) {
      const prevItem = prevById.get(item.id);
      if (!prevItem) {
        changedVisItem = item;
        changedAction = 'add';
      } else if (prevItem.isVisible !== item.isVisible) {
        changedVisItem = item;
        changedAction = item.isVisible ? 'restore' : 'omit';
        if (!item.isVisible) {
          nextProt = registerProtectedInput(nextProt, {
            key: buildProtectedConfigKey(item.id),
            statement: 'config',
            field: item.id,
            label: `Omitted: ${item.label}`,
            value: false,
            source: 'visibility_omission',
          });
        } else if (nextProt[buildProtectedConfigKey(item.id)]) {
          const copy = { ...nextProt };
          delete copy[buildProtectedConfigKey(item.id)];
          nextProt = copy;
        }
      }
    }

    setProtectedUserInputs(nextProt);
    setStatementConfig(nextConfig);

    if (autoCascadeEnabled && changedVisItem) {
      const cascade = applyAutomaticInterconnectedCascade({
        allYearsInputs,
        historicalYearsStore,
        customProjectedOverrides,
        assumptions,
        cellOverrides,
        statementConfig: nextConfig,
        protectedUserInputs: nextProt,
        editedStatement: 'config',
        editedField: changedVisItem.id,
      });
      setCellOverrides(cascade.cellOverrides);
      appendChangeEvent({
        action: changedAction || 'config_change',
        statement: changedVisItem.statement,
        field: changedVisItem.id,
        label: changedVisItem.label,
        newValue: changedVisItem.isVisible,
        autoCascadedCount: cascade.cascadedSummary.length,
        autoCascadedSummary: cascade.cascadedSummary,
      });
    }

    setLabelOverrides(prev => {
      const next = { ...prev };
      nextConfig.forEach(item => {
        const mapping = STATEMENT_CONFIG_TO_OVERRIDE_KEY[item.id];
        const defItem = DEFAULT_STATEMENT_CONFIG_ITEMS.find(d => d.id === item.id);
        if (mapping && defItem) {
          const overrideKey = `${mapping.stmt}_${mapping.field}`;
          if (item.label !== defItem.label) {
            next[overrideKey] = item.label;
          } else if (next[overrideKey] && next[overrideKey] === defItem.label) {
            delete next[overrideKey];
          }
          return;
        }
        const faIdx = FIXED_ASSET_CATEGORY_CONFIG_IDS.indexOf(
          item.id as (typeof FIXED_ASSET_CATEGORY_CONFIG_IDS)[number]
        );
        if (faIdx !== -1 && defItem) {
          const overrideKey = `fa_${faIdx}`;
          if (item.label !== defItem.label) {
            next[overrideKey] = item.label;
          } else if (next[overrideKey]) {
            delete next[overrideKey];
          }
        }
      });
      return next;
    });
  };

  const applyConfigLabelOverrides = (
    items: StatementConfigItem[],
    prevOverrides: StatementLabelOverrides = {}
  ): StatementLabelOverrides => {
    const next: StatementLabelOverrides = { ...prevOverrides };
    Object.values(STATEMENT_CONFIG_TO_OVERRIDE_KEY).forEach(mapping => {
      delete next[`${mapping.stmt}_${mapping.field}`];
    });
    FIXED_ASSET_CATEGORY_CONFIG_IDS.forEach((_, idx) => {
      delete next[`fa_${idx}`];
    });
    items.forEach(item => {
      const defItem = DEFAULT_STATEMENT_CONFIG_ITEMS.find(d => d.id === item.id);
      if (!defItem || item.label === defItem.label) return;
      const mapping = STATEMENT_CONFIG_TO_OVERRIDE_KEY[item.id];
      if (mapping) {
        next[`${mapping.stmt}_${mapping.field}`] = item.label;
        return;
      }
      const faIdx = FIXED_ASSET_CATEGORY_CONFIG_IDS.indexOf(
        item.id as (typeof FIXED_ASSET_CATEGORY_CONFIG_IDS)[number]
      );
      if (faIdx !== -1) {
        next[`fa_${faIdx}`] = item.label;
      }
    });
    return next;
  };

  const handleSaveStatementConfigAsDefault = () => {
    const res = saveStatementConfigAsDefault(statementConfig);
    setHasSavedDefaultConfig(true);
    setSavedDefaultAt(res.savedAt);
  };

  const handleResetStatementConfig = () => {
    const loaded = loadDefaultStatementConfig();
    setStatementConfig(loaded.items);
    setHasSavedDefaultConfig(loaded.hasSavedDefault);
    setSavedDefaultAt(loaded.savedAt);
    setLabelOverrides(prev => applyConfigLabelOverrides(loaded.items, prev));
  };

  const handleResetFactoryStatementConfig = () => {
    const factory = clearSavedDefaultStatementConfig();
    const activeOwnership = normalizeOwnershipType(companyProfile.ownershipType);
    const entityFactory = buildStatementConfigForEntityType(
      companyProfile.entityType,
      factory,
      allYearsInputs.map(y => y.year),
      activeOwnership
    );
    setStatementConfig(entityFactory);
    setHasSavedDefaultConfig(false);
    setSavedDefaultAt(null);
    setLabelOverrides(prev =>
      applyEntityTypeLabelOverrides(
        companyProfile.entityType,
        companyProfile.entityType,
        entityFactory,
        applyConfigLabelOverrides(factory, prev),
        activeOwnership,
        activeOwnership
      )
    );
  };

  // Handler: Update Note title/text edits while keeping live numeric tables & Note 12 calculations dynamic
  const handleUpdateNotes = (updatedNotes: FinancialNoteItem[]) => {
    setNoteEdits(prev => {
      const next = { ...prev };
      updatedNotes.forEach(un => {
        const def = defaultNotes.find(d => d.noteNumber === un.noteNumber);
        if (!def) return;
        const editEntry: { title?: string; textDescription?: string } = {};
        if (un.title !== def.title) editEntry.title = un.title;
        if (un.textDescription !== def.textDescription) editEntry.textDescription = un.textDescription;
        if (editEntry.title !== undefined || editEntry.textDescription !== undefined) {
          next[un.noteNumber] = editEntry;
        } else {
          delete next[un.noteNumber];
        }
      });
      return next;
    });
  };

  // Reset all custom overrides back to pure calculation engine defaults
  const handleResetOverrides = () => {
    setCellOverrides({});
    setLabelOverrides({});
    setNoteEdits({});
    setProtectedUserInputs(prev => {
      const next: Record<string, ProtectedUserInputEntry> = {};
      for (const [k, v] of Object.entries(prev)) {
        if (v.source !== 'statement_cell' && v.source !== 'fixed_asset_cell') {
          next[k] = v;
        }
      }
      return next;
    });
    const activeOwnership = normalizeOwnershipType(companyProfile.ownershipType);
    const defaultConfigForEntity = buildStatementConfigForEntityType(
      companyProfile.entityType,
      statementConfig,
      allYearsInputs.map(y => y.year),
      activeOwnership
    );
    const defaultLabelMap = new Map(
      defaultConfigForEntity.filter(d => !d.isCustom).map(d => [d.id, d.label])
    );
    setStatementConfig(prev =>
      prev.map(item =>
        !item.isCustom && defaultLabelMap.has(item.id)
          ? { ...item, label: defaultLabelMap.get(item.id)! }
          : item
      )
    );
    setLabelOverrides(
      applyEntityTypeLabelOverrides(
        companyProfile.entityType,
        companyProfile.entityType,
        defaultConfigForEntity,
        {},
        activeOwnership,
        activeOwnership
      )
    );
  };

  // Handler: New Case Reset (clears all case-specific inputs, schedule, overrides, and generated projections while preserving templates & configurations)
  const handleConfirmNewCase = () => {
    scheduleVersionRef.current += 1;
    if (periodAnalysisAbortRef.current) {
      periodAnalysisAbortRef.current.abort();
      periodAnalysisAbortRef.current = null;
    }
    const cleanHistYears = [
      ...(DEFAULT_PROJECTION_ASSUMPTIONS.selectedHistoricalYears || INITIAL_HISTORICAL_INPUTS.map(h => h.year)),
    ].sort((a, b) => a - b);
    setCompanyProfile(createCleanCaseCompanyProfile(companyProfile.financialYearEnd));
    setAssumptions({ ...DEFAULT_PROJECTION_ASSUMPTIONS });
    setInputMode('manual');
    setHistoricalYearsStore(
      Object.fromEntries(createZeroHistoricalInputs(cleanHistYears).map(item => [item.year, item]))
    );
    setCustomProjectedOverrides({});
    setAutoFillConfigs({});
    setCellOverrides({});
    setLabelOverrides({});
    setNoteEdits({});
    setParsedSchedule(null);
    setScheduleSnapshot(null);
    setIsScheduleImplemented(false);
    setLastImplementationResult(null);
    setOpenScheduleStudio(false);
    setParsedExcelWorkbook(null);
    setExcelUploadSnapshot(null);
    setIsExcelStatementsApplied(false);
    setOpenExcelUploadStudio(false);
    setAiExcelReportResult(null);
    setLoanVerificationOverrides({});
    setAiLoanAdjustmentResult(null);
    setAiLoanAdjustmentStatus(null);
    setAiLoanAdjustmentSuccess(null);
    setAiLoanAdjustmentError(null);
    setIsAIPeriodAnalysisRunning(false);
    setAiPeriodAnalysisStatus(null);
    setAiPeriodAnalysisError(null);
    setScheduleImplOptions({
      autoIncludeScheduleYears: true,
      alignHistoricalScale: true,
      alignCustomHistoricalToSchedule: false,
    });
    setRectificationSnapshot(null);
    setLastAuditRunAt(null);
    setLastRectificationAppliedCount(null);
    setProtectedUserInputs({});
    setRecentChangeEvents([]);
    setAiReconciliationResult(null);
    setIsAIReconciling(false);
    setAiReconciliationError(null);
    setAiReconciliationSnapshot(null);
    setAiProjLoanPreview(null);
    setIsRecommendingProjLoanAI(false);
    setAiProjLoanError(null);
    setProjLoanUndoSnapshot(null);
    setAppliedAILoanPlanInfo(null);
    const savedCfg = loadDefaultStatementConfig();
    setStatementConfig(savedCfg.items);
    setHasSavedDefaultConfig(savedCfg.hasSavedDefault);
    setSavedDefaultAt(savedCfg.savedAt);
    setLabelOverrides(applyConfigLabelOverrides(savedCfg.items));
    setIsProfileModalOpen(false);
    setIsNewCaseModalOpen(false);
    setCaseResetKey(prev => prev + 1);
    setActiveTab('data-entry');
  };

  const exportSyncOptions = useMemo(
    () => ({ statementConfig, labelOverrides, cellOverrides }),
    [statementConfig, labelOverrides, cellOverrides]
  );

  // Handler: Export Complete Package (Section 76)
  const handleExportPackageExcel = () => {
    exportCompletePackageExcel(
      companyProfile,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      effectiveNotes,
      undefined,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      exportSyncOptions,
      parsedSchedule,
      loanIntegrationReport
    );
  };

  const handleExportPackageWord = () => {
    exportCompletePackageWord(
      companyProfile,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      effectiveNotes,
      undefined,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      exportSyncOptions,
      parsedSchedule,
      loanIntegrationReport
    );
  };

  const handleExportPackagePdf = () => {
    exportCompletePackagePdf(
      companyProfile,
      incomeStatements,
      balanceSheets,
      cashFlowStatements,
      equityStatements,
      fixedAssetsSchedule,
      effectiveNotes,
      undefined,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      exportSyncOptions,
      parsedSchedule,
      loanIntegrationReport
    );
  };

  // Handlers: Export Previous Comparative Pairs & Projected Exact Format Suites
  const handleExportPreviousExcel = () =>
    exportAllPreviousComparativePairsExcel(
      companyProfile,
      previousComparativePairs,
      getPairScopedNotes,
      exportSyncOptions
    );
  const handleExportPreviousWord = () =>
    exportAllPreviousComparativePairsWord(
      companyProfile,
      previousComparativePairs,
      getPairScopedNotes,
      exportSyncOptions
    );
  const handleExportPreviousPdf = () =>
    exportAllPreviousComparativePairsPdf(
      companyProfile,
      previousComparativePairs,
      getPairScopedNotes,
      exportSyncOptions
    );

  const handleExportPreviousPair = (pairId: string, format: 'xlsx' | 'docx' | 'pdf') => {
    const pair = previousComparativePairs.find(p => p.id === pairId);
    if (!pair) return;
    const scopedNotes = getPairScopedNotes(pair.data);
    if (format === 'xlsx')
      exportPreviousFinancialsExcel(companyProfile, pair.data, scopedNotes, exportSyncOptions);
    else if (format === 'docx')
      void exportPreviousFinancialsWord(companyProfile, pair.data, scopedNotes, exportSyncOptions);
    else exportPreviousFinancialsPdf(companyProfile, pair.data, scopedNotes, exportSyncOptions);
  };

  const handleExportProjectedExcel = () =>
    exportProjectedFinancialsExcel(
      companyProfile,
      projectedFormatData,
      exportSyncOptions,
      undefined,
      parsedSchedule,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      loanIntegrationReport
    );
  const handleExportProjectedWord = () =>
    exportProjectedFinancialsWord(
      companyProfile,
      projectedFormatData,
      exportSyncOptions,
      undefined,
      parsedSchedule,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      loanIntegrationReport
    );
  const handleExportProjectedPdf = () =>
    exportProjectedFinancialsPdf(
      companyProfile,
      projectedFormatData,
      exportSyncOptions,
      undefined,
      parsedSchedule,
      isScheduleImplemented ? debtServiceCoverage : undefined,
      loanIntegrationReport
    );

  const selectedHistYears = activeHistoricalInputs.map(y => y.year);
  const selectedProjYears = generatedProjected.map(y => y.year);
  const projectedRangeLabel = selectedProjYears.length > 0
    ? (selectedProjYears.length === 1
        ? `${selectedProjYears[0]}`
        : `${Math.min(...selectedProjYears)}–${Math.max(...selectedProjYears)}`)
    : '';

  return (
    <div className="min-h-screen relative text-slate-900 flex flex-col font-sans bg-[#f4f6f8]">
      {/* Fixed Global Architectural Sunlit Backdrop ("Background.png") */}
      <div className="fixed inset-0 z-0 pointer-events-none overflow-hidden" aria-hidden="true">
        <img
          src="/assets/aistudio/Background_be955592.png"
          alt=""
          className="w-full h-full object-cover object-center select-none"
          onError={(e) => {
            (e.target as HTMLImageElement).style.display = 'none';
          }}
        />
        <div className="absolute inset-0 bg-gradient-to-br from-white/35 via-white/15 to-emerald-50/15" />
      </div>

      <div className="relative z-10 min-h-screen flex flex-col">
        {/* 3-Zone Header Contract */}
        <HeaderNav
          activeTab={activeTab}
          setActiveTab={setActiveTab}
          companyProfile={companyProfile}
          onOpenProfileModal={() => setIsProfileModalOpen(true)}
          onOpenDeveloperModal={() => setIsDeveloperModalOpen(true)}
          onExportPackageExcel={handleExportPackageExcel}
          onExportPackageWord={handleExportPackageWord}
          onExportPackagePdf={handleExportPackagePdf}
          previousComparativePairs={previousComparativePairs}
          onExportPreviousPair={handleExportPreviousPair}
          onExportPreviousExcel={handleExportPreviousExcel}
          onExportPreviousWord={handleExportPreviousWord}
          onExportPreviousPdf={handleExportPreviousPdf}
          projectedYearsRangeLabel={projectedRangeLabel}
          onExportProjectedExcel={handleExportProjectedExcel}
          onExportProjectedWord={handleExportProjectedWord}
          onExportProjectedPdf={handleExportProjectedPdf}
          onStartNewCase={() => setIsNewCaseModalOpen(true)}
          onChangeFinancialYearEnd={handleChangeFinancialYearEnd}
        />

        {/* Main Workspace Body */}
        <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-6 space-y-6">
          {/* First Look Developer Showcase Card with Interactive Horizon & Year Selector */}
          <DeveloperFirstLookCard
            assumptions={assumptions}
            onUpdateAssumptions={handleUpdateAssumptions}
            onOpenDeveloperModal={() => setIsDeveloperModalOpen(true)}
            companyProfile={companyProfile}
            baseYear={baseYearInput.year}
            selectedHistoricalYears={selectedHistYears}
            selectedProjectedYears={selectedProjYears}
            onToggleHistoricalYear={handleToggleHistoricalYear}
            onToggleProjectedYear={handleToggleProjectedYear}
            onSetHistoricalYears={handleSetHistoricalYears}
            onSetProjectedYears={handleSetProjectedYears}
          />

          {activeTab === 'statements' && (
            <StatementsViewer
              companyProfile={companyProfile}
              yearsData={allYearsInputs}
              incomeData={incomeStatements}
              balanceData={balanceSheets}
              cashFlowData={cashFlowStatements}
              equityData={equityStatements}
              fixedAssetsData={fixedAssetsSchedule}
              notes={effectiveNotes}
              statementConfig={statementConfig}
              onUpdateStatementConfig={handleUpdateStatementConfig}
              onResetStatementConfig={handleResetStatementConfig}
              onSaveStatementConfigAsDefault={handleSaveStatementConfigAsDefault}
              onResetFactoryStatementConfig={handleResetFactoryStatementConfig}
              hasSavedDefaultConfig={hasSavedDefaultConfig}
              savedDefaultAt={savedDefaultAt}
              assumptions={assumptions}
              onUpdateAssumptions={handleUpdateAssumptions}
              cellOverrides={cellOverrides}
              labelOverrides={labelOverrides}
              onUpdateStatementValue={handleUpdateStatementValue}
              onUpdateStatementLabel={handleUpdateStatementLabel}
              onUpdateFixedAssetsCategory={handleUpdateFixedAssetsCategory}
              onResetOverrides={handleResetOverrides}
              onUpdateNotes={handleUpdateNotes}
              previousFormatData={previousFormatData}
              previousComparativePairs={previousComparativePairs}
              getPairScopedNotes={getPairScopedNotes}
              projectedFormatData={projectedFormatData}
              formatMode={formatMode}
              onChangeFormatMode={setFormatMode}
              validationIssues={validationIssues}
              selectedHistoricalYears={selectedHistYears}
              selectedProjectedYears={selectedProjYears}
              onToggleHistoricalYear={handleToggleHistoricalYear}
              onToggleProjectedYear={handleToggleProjectedYear}
              onSetHistoricalYears={handleSetHistoricalYears}
              onSetProjectedYears={handleSetProjectedYears}
              onUpdatePrimaryDriver={handleUpdatePrimaryDriver}
              debtServiceCoverage={debtServiceCoverage}
              isScheduleImplemented={isScheduleImplemented}
              parsedSchedule={parsedSchedule}
              loanIntegrationReport={loanIntegrationReport}
              onJumpToRepaymentSchedule={handleJumpToRepaymentSchedule}
              onJumpToExcelUpload={handleJumpToExcelUpload}
              isExcelStatementsApplied={isExcelStatementsApplied}
              aiExcelReportResult={aiExcelReportResult}
              onDismissAIExcelReport={() => setAiExcelReportResult(null)}
              onChangeFinancialYearEnd={handleChangeFinancialYearEnd}
              detectedDiscrepancies={detectedDiscrepancies}
              protectedUserInputs={protectedUserInputs}
              recentChangeEvents={recentChangeEvents}
              autoCascadeEnabled={autoCascadeEnabled}
              onToggleAutoCascade={setAutoCascadeEnabled}
              onToggleProtectedKey={handleToggleProtectedKey}
              aiReconciliationResult={aiReconciliationResult}
              isAIReconciling={isAIReconciling}
              aiReconciliationError={aiReconciliationError}
              onRunAIReconciliation={handleRunAIReconciliation}
              onApproveAIProposal={handleApproveAIProposal}
              onModifyAndApproveAIProposal={handleModifyAndApproveAIProposal}
              onRejectAIProposal={handleRejectAIProposal}
              onApproveAllSafeAIProposals={handleApproveAllSafeAIProposals}
              onDismissAIReconciliation={() => setAiReconciliationResult(null)}
              hasAIReconciliationSnapshot={Boolean(aiReconciliationSnapshot)}
              onUndoAIReconciliation={handleUndoAIReconciliation}
              projectedLoanPlan={projectedLoanPlan}
              aiProjLoanPreview={aiProjLoanPreview}
              isRecommendingProjLoanAI={isRecommendingProjLoanAI}
              aiProjLoanError={aiProjLoanError}
              hasProjLoanUndoSnapshot={Boolean(projLoanUndoSnapshot)}
              onApplyGradualLoanAmortization={() => handleApplyGradualLoanAmortization()}
              onRecommendProjectedLoanWithAI={handleRecommendProjectedLoanWithAI}
              onApplyAIProjectedLoanRecommendation={handleApplyAIProjectedLoanRecommendation}
              onDismissAIProjLoanPreview={() => {
                setAiProjLoanPreview(null);
                setAiProjLoanError(null);
              }}
              onUndoProjLoanAmortization={handleUndoProjLoanAmortization}
            />
          )}

          {activeTab === 'data-entry' && (
            <FinancialDataEntry
              key={caseResetKey}
              yearsData={allYearsInputs}
              onUpdatePrimaryDriver={handleUpdatePrimaryDriver}
              onUpdateYearData={handleUpdateYearData}
              companyProfile={companyProfile}
              onChangeFinancialYearEnd={handleChangeFinancialYearEnd}
              caseResetKey={caseResetKey}
              assumptions={assumptions}
              onUpdateAssumptions={handleUpdateAssumptions}
              onApplyLoanRateToNonLockedYears={handleApplyLoanRateToNonLockedYears}
              inputMode={inputMode}
              onToggleInputMode={setInputMode}
              onGenerateAutomaticProjections={handleGenerateAutomaticProjections}
              incomeStatements={incomeStatements}
              balanceSheets={balanceSheets}
              cashFlowStatements={cashFlowStatements}
              autoFillConfigs={autoFillConfigs}
              onApplyAutoFill={handleApplyAutoFill}
              onClearAutoFill={handleClearAutoFill}
              validationIssues={validationIssues}
              selectedHistoricalYears={selectedHistYears}
              selectedProjectedYears={selectedProjYears}
              onToggleHistoricalYear={handleToggleHistoricalYear}
              onToggleProjectedYear={handleToggleProjectedYear}
              onSetHistoricalYears={handleSetHistoricalYears}
              onSetProjectedYears={handleSetProjectedYears}
              parsedSchedule={parsedSchedule}
              onSetParsedSchedule={handleSetParsedSchedule}
              scheduleSnapshot={scheduleSnapshot}
              isScheduleImplemented={isScheduleImplemented}
              lastImplementationResult={lastImplementationResult}
              debtServiceCoverage={debtServiceCoverage}
              scheduleImplOptions={scheduleImplOptions}
              onUpdateScheduleImplOptions={setScheduleImplOptions}
              onImplementRepaymentSchedule={handleImplementRepaymentSchedule}
              onRevertScheduleSnapshot={handleRevertScheduleSnapshot}
              onUnlockScheduleYear={handleUnlockScheduleYear}
              initialShowScheduleStudio={openScheduleStudio || isScheduleImplemented || parsedSchedule !== null}
              loanIntegrationReport={loanIntegrationReport}
              loanVerificationOverrides={loanVerificationOverrides}
              onUpdateLoanVerificationOverrides={handleUpdateLoanVerificationOverrides}
              onApplyScheduleMetadataCorrections={handleApplyScheduleMetadataCorrections}
              onImplementAILoanAdjustment={handleImplementAILoanAdjustment}
              isAILoanAdjustmentRunning={isAILoanAdjustmentRunning}
              aiLoanAdjustmentStatus={aiLoanAdjustmentStatus}
              aiLoanAdjustmentSuccess={aiLoanAdjustmentSuccess}
              onDismissAILoanAdjustmentSuccess={() => setAiLoanAdjustmentSuccess(null)}
              aiLoanAdjustmentError={aiLoanAdjustmentError}
              onDismissAILoanAdjustmentError={() => setAiLoanAdjustmentError(null)}
              aiLoanAdjustmentResult={aiLoanAdjustmentResult}
              isAIPeriodAnalysisRunning={isAIPeriodAnalysisRunning}
              aiPeriodAnalysisStatus={aiPeriodAnalysisStatus}
              aiPeriodAnalysisError={aiPeriodAnalysisError}
              onRetryAIPeriodAnalysis={handleRetryAIPeriodAnalysis}
              parsedExcelWorkbook={parsedExcelWorkbook}
              onSetParsedExcelWorkbook={setParsedExcelWorkbook}
              excelUploadSnapshot={excelUploadSnapshot}
              isExcelStatementsApplied={isExcelStatementsApplied}
              onApplyUploadedExcelWorkbook={handleApplyUploadedExcelWorkbook}
              onRevertExcelSnapshot={handleRevertExcelSnapshot}
              initialShowExcelUploadStudio={openExcelUploadStudio || isExcelStatementsApplied || parsedExcelWorkbook !== null}
              onOpenCompanyModal={() => setIsProfileModalOpen(true)}
              onJumpToStatements={() => setActiveTab('statements')}
              detectedDiscrepancies={detectedDiscrepancies}
              protectedUserInputs={protectedUserInputs}
              recentChangeEvents={recentChangeEvents}
              autoCascadeEnabled={autoCascadeEnabled}
              onToggleAutoCascade={setAutoCascadeEnabled}
              onToggleProtectedKey={handleToggleProtectedKey}
              aiReconciliationResult={aiReconciliationResult}
              isAIReconciling={isAIReconciling}
              aiReconciliationError={aiReconciliationError}
              onRunAIReconciliation={handleRunAIReconciliation}
              onApproveAIProposal={handleApproveAIProposal}
              onModifyAndApproveAIProposal={handleModifyAndApproveAIProposal}
              onRejectAIProposal={handleRejectAIProposal}
              onApproveAllSafeAIProposals={handleApproveAllSafeAIProposals}
              onDismissAIReconciliation={() => setAiReconciliationResult(null)}
              hasAIReconciliationSnapshot={Boolean(aiReconciliationSnapshot)}
              onUndoAIReconciliation={handleUndoAIReconciliation}
              projectedLoanPlan={projectedLoanPlan}
              aiProjLoanPreview={aiProjLoanPreview}
              isRecommendingProjLoanAI={isRecommendingProjLoanAI}
              aiProjLoanError={aiProjLoanError}
              hasProjLoanUndoSnapshot={Boolean(projLoanUndoSnapshot)}
              onApplyGradualLoanAmortization={() => handleApplyGradualLoanAmortization()}
              onRecommendProjectedLoanWithAI={handleRecommendProjectedLoanWithAI}
              onApplyAIProjectedLoanRecommendation={handleApplyAIProjectedLoanRecommendation}
              onDismissAIProjLoanPreview={() => {
                setAiProjLoanPreview(null);
                setAiProjLoanError(null);
              }}
              onUndoProjLoanAmortization={handleUndoProjLoanAmortization}
            />
          )}

          {activeTab === 'configuration' && (
            <StatementConfigView
              configItems={statementConfig}
              onUpdateConfig={handleUpdateStatementConfig}
              onResetDefaults={handleResetStatementConfig}
              onSaveAsDefault={handleSaveStatementConfigAsDefault}
              onResetFactoryDefaults={handleResetFactoryStatementConfig}
              hasSavedDefault={hasSavedDefaultConfig}
              savedDefaultAt={savedDefaultAt}
              years={allYearsInputs.map(y => y.year)}
              entityType={companyProfile.entityType}
              ownershipType={companyProfile.ownershipType}
            />
          )}

          {activeTab === 'projections' && (
            <ProjectionEngineView
              assumptions={assumptions}
              onUpdateAssumptions={handleUpdateAssumptions}
              onApplyAndRecalculate={() => setActiveTab('statements')}
              onResetDefaults={() => setAssumptions(DEFAULT_PROJECTION_ASSUMPTIONS)}
              selectedHistoricalYears={selectedHistYears}
              selectedProjectedYears={selectedProjYears}
              onToggleHistoricalYear={handleToggleHistoricalYear}
              onToggleProjectedYear={handleToggleProjectedYear}
              onSetHistoricalYears={handleSetHistoricalYears}
              onSetProjectedYears={handleSetProjectedYears}
              financialYearEnd={companyProfile.financialYearEnd}
              companyProfile={companyProfile}
              projectedLoanPlan={projectedLoanPlan}
              aiProjLoanPreview={aiProjLoanPreview}
              isRecommendingProjLoanAI={isRecommendingProjLoanAI}
              aiProjLoanError={aiProjLoanError}
              hasProjLoanUndoSnapshot={Boolean(projLoanUndoSnapshot)}
              onApplyGradualLoanAmortization={() => handleApplyGradualLoanAmortization()}
              onRecommendProjectedLoanWithAI={handleRecommendProjectedLoanWithAI}
              onApplyAIProjectedLoanRecommendation={handleApplyAIProjectedLoanRecommendation}
              onDismissAIProjLoanPreview={() => {
                setAiProjLoanPreview(null);
                setAiProjLoanError(null);
              }}
              onUndoProjLoanAmortization={handleUndoProjLoanAmortization}
            />
          )}

          {activeTab === 'reconciliation' && (
            <CashFlowReconciliationAudit
              cashFlowYears={cashFlowStatements}
              balanceSheetYears={balanceSheets}
              companyProfile={companyProfile}
              validationIssues={validationIssues}
              debtServiceCoverage={debtServiceCoverage}
              isScheduleImplemented={isScheduleImplemented}
              parsedSchedule={parsedSchedule}
              loanIntegrationReport={loanIntegrationReport}
              onJumpToRepaymentSchedule={handleJumpToRepaymentSchedule}
              auditReport={charteredAuditReport}
              lastAuditRunAt={lastAuditRunAt}
              lastRectificationAppliedCount={lastRectificationAppliedCount}
              hasRectificationSnapshot={Boolean(rectificationSnapshot)}
              onRunAudit={handleRunCharteredAudit}
              onInstantRectification={handleInstantRectification}
              onUndoLastRectification={handleUndoLastRectification}
              onOpenEntitySetup={() => setIsProfileModalOpen(true)}
              detectedDiscrepancies={detectedDiscrepancies}
              protectedUserInputs={protectedUserInputs}
              recentChangeEvents={recentChangeEvents}
              autoCascadeEnabled={autoCascadeEnabled}
              onToggleAutoCascade={setAutoCascadeEnabled}
              onToggleProtectedKey={handleToggleProtectedKey}
              aiReconciliationResult={aiReconciliationResult}
              isAIReconciling={isAIReconciling}
              aiReconciliationError={aiReconciliationError}
              onRunAIReconciliation={handleRunAIReconciliation}
              onApproveAIProposal={handleApproveAIProposal}
              onModifyAndApproveAIProposal={handleModifyAndApproveAIProposal}
              onRejectAIProposal={handleRejectAIProposal}
              onApproveAllSafeAIProposals={handleApproveAllSafeAIProposals}
              onDismissAIReconciliation={() => setAiReconciliationResult(null)}
              hasAIReconciliationSnapshot={Boolean(aiReconciliationSnapshot)}
              onUndoAIReconciliation={handleUndoAIReconciliation}
              projectedLoanPlan={projectedLoanPlan}
              aiProjLoanPreview={aiProjLoanPreview}
              isRecommendingProjLoanAI={isRecommendingProjLoanAI}
              aiProjLoanError={aiProjLoanError}
              hasProjLoanUndoSnapshot={Boolean(projLoanUndoSnapshot)}
              onApplyGradualLoanAmortization={() => handleApplyGradualLoanAmortization()}
              onRecommendProjectedLoanWithAI={handleRecommendProjectedLoanWithAI}
              onApplyAIProjectedLoanRecommendation={handleApplyAIProjectedLoanRecommendation}
              onDismissAIProjLoanPreview={() => {
                setAiProjLoanPreview(null);
                setAiProjLoanError(null);
              }}
              onUndoProjLoanAmortization={handleUndoProjLoanAmortization}
            />
          )}
        </main>

        {/* Modals */}
        <CompanyProfileModal
          isOpen={isProfileModalOpen}
          onClose={() => setIsProfileModalOpen(false)}
          profile={companyProfile}
          onSave={handleSaveCompanyProfile}
        />

        <DeveloperProfileModal
          isOpen={isDeveloperModalOpen}
          onClose={() => setIsDeveloperModalOpen(false)}
        />

        {isNewCaseModalOpen && (
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 backdrop-blur-xs p-4"
            role="dialog"
            aria-modal="true"
            aria-labelledby="new-case-modal-title"
          >
            <div className="bg-white border border-slate-200 rounded-2xl shadow-2xl max-w-md w-full p-6 space-y-4">
              <div className="space-y-1.5">
                <h3 id="new-case-modal-title" className="text-base font-bold text-slate-900">
                  Start a New Case?
                </h3>
                <p className="text-xs text-slate-600 leading-relaxed">
                  This will clear all entered entity details, year-wise financial figures, uploaded repayment schedules, custom overrides, and generated projections so you can prepare a completely clean case.
                </p>
                <p className="text-[11px] text-emerald-700 font-medium bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2">
                  Default statement formats, templates, configurations, and calculation engines will remain preserved.
                </p>
              </div>
              <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setIsNewCaseModalOpen(false)}
                  className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-lg transition-colors"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleConfirmNewCase}
                  className="px-4 py-2 text-xs font-semibold text-white bg-emerald-600 hover:bg-emerald-700 rounded-lg shadow-xs transition-colors"
                >
                  Clear &amp; Start New Case
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Quiet Professional Footer */}
        <footer className="border-t border-slate-200/90 bg-white/80 backdrop-blur-md py-5 text-xs text-slate-600 mt-8">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 flex flex-col sm:flex-row items-center justify-between gap-4">
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-bold text-slate-900">Financials with Tuhin</span>
              <span aria-hidden="true">·</span>
              <span>Section 76 Compliance Architecture</span>
              <span aria-hidden="true">·</span>
              <span>Five Standard Statements & Notes</span>
            </div>

            <div className="flex flex-wrap items-center gap-4 text-[11px]">
              <button
                onClick={() => setIsDeveloperModalOpen(true)}
                className="font-semibold text-emerald-700 hover:text-emerald-600 transition-colors"
              >
                Developer: Mohammad Towhidul Akbar Tuhin (Officer, Sammilito Islami Bank PLC)
              </button>
              <span aria-hidden="true">·</span>
              <span className="text-slate-500">BBA (Heriot-Watt, UK) · MBA (CU)</span>
            </div>
          </div>
        </footer>
      </div>
    </div>
  );
}
