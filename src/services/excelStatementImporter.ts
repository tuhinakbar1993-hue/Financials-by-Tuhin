import * as XLSX from 'xlsx';
import {
  AIUploadedReportGenerationResult,
  CompanyProfile,
  CurrencySymbol,
  ExcelUploadSnapshot,
  ExcelWorkbookSheetPayload,
  FinancialYearEndOption,
  MultiplierUnit,
  ProjectionAssumptions,
  StatementCellOverrides,
  StatementConfigItem,
  StatementFormatMode,
  UploadedExcelExtractedCustomItem,
  UploadedExcelExtractedYear,
  UploadedExcelParsedWorkbook,
  YearDataInput,
} from '../types/financial';
import {
  generateProjectedYears,
  normalizeFinancialYearEnd,
} from './financialEngine';

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;
const roundExcelFloat = (n: number): number => Math.round((n + Number.EPSILON) * 1_000_000) / 1_000_000;

function formatCellValue(cell: unknown): string | number | null {
  if (cell === null || cell === undefined) return null;
  if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
    const yyyy = cell.getFullYear();
    const mm = String(cell.getMonth() + 1).padStart(2, '0');
    const dd = String(cell.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  if (typeof cell === 'number') {
    if (!Number.isFinite(cell)) return null;
    return roundExcelFloat(cell);
  }
  if (typeof cell === 'boolean') {
    return cell ? 'TRUE' : 'FALSE';
  }
  const str = String(cell).trim();
  return str.length > 0 ? str : null;
}

export async function readExcelWorkbookForAI(file: File): Promise<ExcelWorkbookSheetPayload[]> {
  const lowerName = file.name.toLowerCase();
  if (!/\.(xlsx|xls|xlsm|xlsb|csv)$/i.test(lowerName)) {
    throw new Error('Please upload a valid Excel workbook (.xlsx, .xls, .xlsm, .xlsb) or .csv file.');
  }

  const buf = await file.arrayBuffer();
  const workbook = XLSX.read(new Uint8Array(buf), {
    type: 'array',
    cellDates: true,
  });

  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('The uploaded Excel file contains no readable worksheets.');
  }

  const sheets: ExcelWorkbookSheetPayload[] = [];
  for (const sheetName of workbook.SheetNames.slice(0, 30)) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      raw: true,
      defval: null,
    });

    const cleanedRows: (string | number | null)[][] = [];
    for (const rawRow of rawMatrix.slice(0, 450)) {
      if (!Array.isArray(rawRow)) continue;
      const converted = rawRow.slice(0, 40).map(formatCellValue);
      while (converted.length > 0 && converted[converted.length - 1] === null) {
        converted.pop();
      }
      if (converted.some(c => c !== null)) {
        cleanedRows.push(converted);
      }
    }

    if (cleanedRows.length > 0) {
      sheets.push({
        sheetName,
        rowCount: cleanedRows.length,
        colCount: cleanedRows.reduce((m, r) => Math.max(m, r.length), 0),
        rows: cleanedRows,
      });
    }
  }

  if (sheets.length === 0) {
    throw new Error('All worksheets in the uploaded Excel file are empty.');
  }

  return sheets;
}

function normalizeCurrency(val: unknown): CurrencySymbol | undefined {
  if (typeof val !== 'string') return undefined;
  const trimmed = val.trim();
  const upper = trimmed.toUpperCase();
  if (upper === 'BDT' || trimmed === '৳' || upper.includes('TAKA')) return '৳';
  if (upper === 'USD' || trimmed === '$' || upper.includes('DOLLAR')) return '$';
  if (upper === 'EUR' || trimmed === '€' || upper.includes('EURO')) return '€';
  if (upper === 'GBP' || trimmed === '£' || upper.includes('POUND')) return '£';
  if (upper === 'AED' || upper.includes('DIRHAM')) return 'AED';
  if (upper === 'INR' || trimmed === '₹' || upper.includes('RUPEE')) return '₹';
  if (upper === 'JPY' || trimmed === '¥' || upper.includes('YEN')) return '¥';
  return undefined;
}

function normalizeUnit(val: unknown): MultiplierUnit | undefined {
  if (typeof val !== 'string') return undefined;
  const lower = val.trim().toLowerCase();
  if (lower.includes('billion')) return 'Billions';
  if (lower.includes('million')) return 'Millions';
  if (lower.includes('thousand')) return 'Thousands';
  if (lower.includes('unit') || lower.includes('actual') || lower.includes('full')) return 'Units';
  return undefined;
}

function normalizeFyEndOption(val: unknown): FinancialYearEndOption | undefined {
  if (typeof val !== 'string' || !val.trim()) return undefined;
  return normalizeFinancialYearEnd(val);
}

export async function parseFinancialStatementsExcelViaAI(file: File): Promise<UploadedExcelParsedWorkbook> {
  const sheets = await readExcelWorkbookForAI(file);
  const res = await fetch('/api/financial-statements/parse-excel', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      fileName: file.name,
      sheets,
    }),
  });

  const data = (await res.json().catch(() => ({}))) as Record<string, unknown>;
  if (!res.ok) {
    throw new Error(
      typeof data.error === 'string' && data.error.trim()
        ? data.error
        : `Failed to parse Excel financial statements (HTTP ${res.status}).`
    );
  }

  const rawMeta = (data.detectedMetadata && typeof data.detectedMetadata === 'object'
    ? data.detectedMetadata
    : {}) as Record<string, unknown>;

  return {
    sourceFileName: typeof data.sourceFileName === 'string' ? data.sourceFileName : file.name,
    uploadedAt: typeof data.uploadedAt === 'string' ? data.uploadedAt : new Date().toISOString(),
    modelUsed: typeof data.modelUsed === 'string' ? data.modelUsed : undefined,
    fallbackUsed: Boolean(data.fallbackUsed),
    sheetNames: Array.isArray(data.sheetNames) ? data.sheetNames.map(String) : sheets.map(s => s.sheetName),
    detectedMetadata: {
      companyName: typeof rawMeta.companyName === 'string' && rawMeta.companyName.trim() ? rawMeta.companyName.trim() : undefined,
      registeredAddress:
        typeof rawMeta.registeredAddress === 'string' && rawMeta.registeredAddress.trim()
          ? rawMeta.registeredAddress.trim()
          : undefined,
      reportingCurrency: normalizeCurrency(rawMeta.reportingCurrency),
      reportingUnit: normalizeUnit(rawMeta.reportingUnit),
      financialYearEnd: normalizeFyEndOption(rawMeta.financialYearEnd),
      auditorName: typeof rawMeta.auditorName === 'string' && rawMeta.auditorName.trim() ? rawMeta.auditorName.trim() : undefined,
      notes: typeof rawMeta.notes === 'string' && rawMeta.notes.trim() ? rawMeta.notes.trim() : undefined,
    },
    years: Array.isArray(data.years) ? (data.years as UploadedExcelExtractedYear[]) : [],
    customItems: Array.isArray(data.customItems)
      ? (data.customItems as UploadedExcelExtractedCustomItem[])
      : [],
    warnings: Array.isArray(data.warnings) ? data.warnings.map(String) : [],
  };
}

export type ExcelPeriodSyncMode = 'uploaded_only' | 'keep_selected' | 'merge_with_current';

export interface YearSelectionDecision {
  year: number;
  included: boolean;
  classification: 'previous' | 'projected';
}

export interface MetadataApplyFlags {
  companyName: boolean;
  registeredAddress: boolean;
  reportingCurrency: boolean;
  reportingUnit: boolean;
  financialYearEnd: boolean;
  auditorName: boolean;
}

export interface ApplyUploadedExcelParams {
  parsedWorkbook: UploadedExcelParsedWorkbook;
  yearSelections: YearSelectionDecision[];
  periodSyncMode: ExcelPeriodSyncMode;
  metadataFlags: MetadataApplyFlags;
  currentCompanyProfile: CompanyProfile;
  currentAssumptions: ProjectionAssumptions;
  currentHistoricalYearsStore: Record<number, YearDataInput>;
  currentCustomProjectedOverrides: Record<number, YearDataInput>;
  currentCellOverrides: StatementCellOverrides;
  currentStatementConfig: StatementConfigItem[];
  aiReportResult?: AIUploadedReportGenerationResult | null;
}

export interface ApplyUploadedExcelResult {
  nextCompanyProfile: CompanyProfile;
  nextAssumptions: ProjectionAssumptions;
  nextHistoricalYearsStore: Record<number, YearDataInput>;
  nextCustomProjectedOverrides: Record<number, YearDataInput>;
  nextCellOverrides: StatementCellOverrides;
  nextStatementConfig: StatementConfigItem[];
  appliedPreviousYears: number[];
  appliedProjectedYears: number[];
}

export function resolveEffectiveCompanyProfileFromUpload(
  currentCompanyProfile: CompanyProfile,
  parsedWorkbook: UploadedExcelParsedWorkbook,
  metadataFlags: MetadataApplyFlags
): CompanyProfile {
  const meta = parsedWorkbook.detectedMetadata || {};
  return {
    ...currentCompanyProfile,
    companyName:
      metadataFlags.companyName && meta.companyName ? meta.companyName : currentCompanyProfile.companyName,
    registeredAddress:
      metadataFlags.registeredAddress && meta.registeredAddress
        ? meta.registeredAddress
        : currentCompanyProfile.registeredAddress,
    reportingCurrency:
      metadataFlags.reportingCurrency && meta.reportingCurrency
        ? meta.reportingCurrency
        : currentCompanyProfile.reportingCurrency,
    reportingUnit:
      metadataFlags.reportingUnit && meta.reportingUnit
        ? meta.reportingUnit
        : currentCompanyProfile.reportingUnit,
    financialYearEnd:
      metadataFlags.financialYearEnd && meta.financialYearEnd
        ? normalizeFinancialYearEnd(meta.financialYearEnd)
        : currentCompanyProfile.financialYearEnd,
    auditorName:
      metadataFlags.auditorName && meta.auditorName ? meta.auditorName : currentCompanyProfile.auditorName,
  };
}

export async function generateFinancialReportsFromUploadViaAI(params: {
  parsedWorkbook: UploadedExcelParsedWorkbook;
  yearSelections: YearSelectionDecision[];
  periodSyncMode: ExcelPeriodSyncMode;
  metadataFlags: MetadataApplyFlags;
  currentCompanyProfile: CompanyProfile;
  currentAssumptions: ProjectionAssumptions;
}): Promise<AIUploadedReportGenerationResult> {
  const {
    parsedWorkbook,
    yearSelections,
    periodSyncMode,
    metadataFlags,
    currentCompanyProfile,
    currentAssumptions,
  } = params;

  const effectiveProfile = resolveEffectiveCompanyProfileFromUpload(
    currentCompanyProfile,
    parsedWorkbook,
    metadataFlags
  );

  const selectionMap = new Map<number, YearSelectionDecision>();
  yearSelections.forEach(sel => selectionMap.set(sel.year, sel));

  const includedYears = parsedWorkbook.years
    .filter(y => {
      const sel = selectionMap.get(y.year);
      return sel ? sel.included : true;
    })
    .map(y => ({
      ...y,
      classification: selectionMap.get(y.year)?.classification ?? y.classification,
    }))
    .sort((a, b) => a.year - b.year);

  const resolvedPeriods = computeResolvedPeriodsForUpload({
    includedYears: includedYears.map(y => ({ year: y.year, classification: y.classification })),
    periodSyncMode,
    currentAssumptions,
  });

  const res = await fetch('/api/financial-statements/generate-reports', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      entitySetup: effectiveProfile,
      periodSelection: {
        periodSyncMode,
        selectedPreviousYears: resolvedPeriods.finalHistoricalYears,
        selectedProjectedYears: resolvedPeriods.finalProjectedYears,
      },
      years: includedYears,
      customItems: parsedWorkbook.customItems || [],
    }),
  });

  const data = (await res.json().catch(() => ({}))) as Record<string, unknown>;
  if (!res.ok) {
    throw new Error(
      typeof data.error === 'string' && data.error.trim()
        ? data.error
        : `Failed to verify & generate reports with AI (HTTP ${res.status}).`
    );
  }

  const rawRec = data.recommendedFormatMode;
  const recommendedFormatMode: StatementFormatMode =
    rawRec === 'previous_format' || rawRec === 'previous'
      ? 'previous_format'
      : rawRec === 'projected_format' || rawRec === 'projected'
      ? 'projected_format'
      : 'section76';

  const rawNotes =
    data.noteNarratives && typeof data.noteNarratives === 'object'
      ? (data.noteNarratives as Record<string, unknown>)
      : {};

  return {
    generatedAt: typeof data.generatedAt === 'string' ? data.generatedAt : new Date().toISOString(),
    modelUsed: typeof data.modelUsed === 'string' ? data.modelUsed : 'gemini-4-hydrogen',
    fallbackUsed: Boolean(data.fallbackUsed),
    executiveSummary:
      typeof data.executiveSummary === 'string'
        ? data.executiveSummary
        : 'Uploaded statements verified against Entity Setup and Period Selection.',
    recommendedFormatMode,
    reconciliationFindings: Array.isArray(data.reconciliationFindings)
      ? data.reconciliationFindings.filter((f): f is string => typeof f === 'string')
      : [],
    noteNarratives: {
      note1CorporateInfo:
        typeof rawNotes.note1CorporateInfo === 'string' ? rawNotes.note1CorporateInfo : undefined,
      note2BasisOfPreparation:
        typeof rawNotes.note2BasisOfPreparation === 'string' ? rawNotes.note2BasisOfPreparation : undefined,
    },
    customItemSectionOverrides: Array.isArray(data.customItemSectionOverrides)
      ? (data.customItemSectionOverrides as AIUploadedReportGenerationResult['customItemSectionOverrides'])
      : [],
  };
}

const STANDARD_INCOME_KEYS = [
  'revenue',
  'costOfSales',
  'grossProfit',
  'operatingExpenses',
  'depreciationExpense',
  'operatingProfit',
  'interestIncome',
  'financeCost',
  'profitBeforeTax',
  'taxExpense',
  'netProfit',
] as const;

const STANDARD_BS_KEYS = [
  'cashAndEquivalents',
  'tradeReceivables',
  'otherReceivables',
  'closingInventory',
  'otherCurrentAssets',
  'propertyPlantEquipment',
  'intangibleAssets',
  'otherNonCurrentAssets',
  'tradePayables',
  'otherPayables',
  'shortTermBorrowings',
  'currentTaxPayable',
  'longTermBorrowings',
  'shareCapital',
  'retainedEarnings',
  'reserves',
] as const;

const STANDARD_BS_SUBTOTAL_KEYS = [
  'totalCurrentAssets',
  'totalNonCurrentAssets',
  'totalAssets',
  'totalCurrentLiabilities',
  'totalNonCurrentLiabilities',
  'totalLiabilities',
  'totalEquity',
  'totalLiabilitiesAndEquity',
] as const;

const STANDARD_CF_KEYS = [
  'profitBeforeTax',
  'adjDepreciation',
  'adjAmortization',
  'adjFinanceCost',
  'adjInterestIncome',
  'adjLossGainDisposal',
  'operatingProfitBeforeWC',
  'changeInInventory',
  'changeInReceivables',
  'changeInOtherReceivables',
  'changeInOtherCA',
  'changeInPayables',
  'changeInOtherPayables',
  'cashGeneratedFromOperations',
  'incomeTaxPaid',
  'financeCostPaid',
  'netCashFromOperating',
  'purchasePPE',
  'salePPE',
  'purchaseIntangibles',
  'interestReceived',
  'dividendsReceived',
  'netCashFromInvesting',
  'financingProceedsShares',
  'financingProceedsBorrowings',
  'repaymentOfBorrowings',
  'financingRepaymentBorrowings',
  'financingDividendsPaid',
  'directlyEnteredFinancingCashFlow',
  'netCashFromFinancing',
  'netChangeInCash',
  'openingCash',
  'closingCashCalculated',
] as const;

const STANDARD_EQ_KEYS = [
  'openingShareCapital',
  'shareCapitalIssued',
  'closingShareCapital',
  'openingRetainedEarnings',
  'netProfitForYear',
  'dividendsPaid',
  'closingRetainedEarnings',
  'openingReserves',
  'otherComprehensiveIncome',
  'closingReserves',
  'totalOpeningEquity',
  'totalClosingEquity',
] as const;

const PREVIOUS_OPEX_KEYS = [
  'salaryAndAllowances',
  'telephoneAndMobileBill',
  'postageAndCourier',
  'electricCharges',
  'entertainment',
  'printingAndStationery',
  'generalExpenses',
  'licenceAndRenewals',
  'auditAndProfessionalFee',
  'travellingAndConveyance',
  'newspaperAndPeriodicals',
  'sellingExp',
] as const;

function clearYearFromOverrides(
  overrides: StatementCellOverrides,
  year: number
): StatementCellOverrides {
  const next: StatementCellOverrides = {};
  Object.entries(overrides).forEach(([key, yrMap]) => {
    if (!yrMap || typeof yrMap !== 'object') return;
    const copy = { ...yrMap };
    delete copy[year];
    if (Object.keys(copy).length > 0) {
      next[key] = copy;
    }
  });
  return next;
}

function setOverride(
  overrides: StatementCellOverrides,
  prefix: string,
  field: string,
  year: number,
  val: number
) {
  const key = `${prefix}_${field}`;
  if (!overrides[key]) overrides[key] = {};
  overrides[key][year] = val;
}

export function computeResolvedPeriodsForUpload(params: {
  includedYears: Array<{ year: number; classification: 'previous' | 'projected' }>;
  periodSyncMode: ExcelPeriodSyncMode;
  currentAssumptions: ProjectionAssumptions;
}): {
  uploadedPreviousYears: number[];
  uploadedProjectedYears: number[];
  finalHistoricalYears: number[];
  finalProjectedYears: number[];
} {
  const { includedYears, periodSyncMode, currentAssumptions } = params;
  const uploadedPreviousYears = includedYears
    .filter(y => y.classification === 'previous')
    .map(y => y.year)
    .sort((a, b) => a - b);
  const uploadedProjectedYears = includedYears
    .filter(y => y.classification === 'projected')
    .map(y => y.year)
    .sort((a, b) => a - b);

  const existingHistYears =
    currentAssumptions.selectedHistoricalYears && currentAssumptions.selectedHistoricalYears.length > 0
      ? [...currentAssumptions.selectedHistoricalYears].sort((a, b) => a - b)
      : [2023, 2024, 2025];
  const existingProjYears =
    currentAssumptions.selectedProjectedYears && currentAssumptions.selectedProjectedYears.length > 0
      ? [...currentAssumptions.selectedProjectedYears].sort((a, b) => a - b)
      : Array.from(
          { length: Math.max(1, currentAssumptions.projectedYearsCount || 5) },
          (_, i) => (existingHistYears[existingHistYears.length - 1] ?? 2025) + i + 1
        );

  let finalHistoricalYears: number[];
  let finalProjectedYears: number[];

  if (periodSyncMode === 'keep_selected') {
    finalHistoricalYears = existingHistYears.length > 0 ? existingHistYears : uploadedPreviousYears;
    finalProjectedYears = existingProjYears.length > 0 ? existingProjYears : uploadedProjectedYears;
  } else if (periodSyncMode === 'uploaded_only') {
    if (uploadedPreviousYears.length > 0) {
      finalHistoricalYears = [...uploadedPreviousYears];
    } else if (uploadedProjectedYears.length > 0) {
      const minProj = uploadedProjectedYears[0];
      const earlierHist = existingHistYears.filter(y => y < minProj);
      finalHistoricalYears = earlierHist.length > 0 ? earlierHist : [minProj - 1];
    } else {
      finalHistoricalYears = [...existingHistYears];
    }

    if (uploadedProjectedYears.length > 0) {
      finalProjectedYears = [...uploadedProjectedYears];
    } else {
      const lastHist = finalHistoricalYears[finalHistoricalYears.length - 1] ?? 2025;
      const count = Math.max(1, currentAssumptions.projectedYearsCount || existingProjYears.length || 5);
      // Generate consecutive projected years immediately following lastHist without gaps
      finalProjectedYears = Array.from({ length: count }, (_, i) => lastHist + i + 1);
    }
  } else {
    const mergedHist = new Set<number>([
      ...existingHistYears.filter(y => !uploadedProjectedYears.includes(y)),
      ...uploadedPreviousYears,
    ]);
    finalHistoricalYears = Array.from(mergedHist).sort((a, b) => a - b);

    const maxHist = finalHistoricalYears[finalHistoricalYears.length - 1] ?? 2025;
    const mergedProj = new Set<number>([
      ...existingProjYears.filter(y => !uploadedPreviousYears.includes(y) && y > maxHist),
      ...uploadedProjectedYears,
    ]);
    finalProjectedYears =
      mergedProj.size > 0
        ? Array.from(mergedProj).sort((a, b) => a - b)
        : Array.from({ length: Math.max(1, currentAssumptions.projectedYearsCount || 5) }, (_, i) => maxHist + i + 1);
  }

  return {
    uploadedPreviousYears,
    uploadedProjectedYears,
    finalHistoricalYears,
    finalProjectedYears,
  };
}

export function applyUploadedFinancialStatementsToModel(
  params: ApplyUploadedExcelParams
): ApplyUploadedExcelResult {
  const {
    parsedWorkbook,
    yearSelections,
    periodSyncMode,
    metadataFlags,
    currentCompanyProfile,
    currentAssumptions,
    currentHistoricalYearsStore,
    currentCustomProjectedOverrides,
    currentCellOverrides,
    currentStatementConfig,
    aiReportResult,
  } = params;

  const nextCompanyProfile = resolveEffectiveCompanyProfileFromUpload(
    currentCompanyProfile,
    parsedWorkbook,
    metadataFlags
  );

  const selectionMap = new Map<number, YearSelectionDecision>();
  yearSelections.forEach(sel => selectionMap.set(sel.year, sel));

  const includedYears = parsedWorkbook.years
    .filter(y => {
      const sel = selectionMap.get(y.year);
      return sel ? sel.included : true;
    })
    .map(y => ({
      data: y,
      classification: selectionMap.get(y.year)?.classification ?? y.classification,
    }))
    .sort((a, b) => a.data.year - b.data.year);

  let nextHistoricalYearsStore: Record<number, YearDataInput> = { ...currentHistoricalYearsStore };
  let nextCustomProjectedOverrides: Record<number, YearDataInput> = { ...currentCustomProjectedOverrides };
  let nextCellOverrides: StatementCellOverrides = { ...currentCellOverrides };

  for (const { data: yrData, classification } of includedYears) {
    const yr = yrData.year;
    const isProjected = classification === 'projected';
    nextCellOverrides = clearYearFromOverrides(nextCellOverrides, yr);

    const inc = yrData.income || {};
    const bs = yrData.balanceSheet || {};
    const cf = yrData.cashFlow || {};
    const eq = yrData.equity || {};
    const fa = yrData.fixedAssets || {};
    const opexBreak = yrData.previousOpexBreakdown || {};

    const hasIS = Object.values(inc).some(v => typeof v === 'number' && Number.isFinite(v));
    const hasBS = Object.values(bs).some(v => typeof v === 'number' && Number.isFinite(v));
    const hasCF = Object.values(cf).some(v => typeof v === 'number' && Number.isFinite(v));
    const hasEQ = Object.values(eq).some(v => typeof v === 'number' && Number.isFinite(v));
    const hasFA = Object.values(fa).some(v => typeof v === 'number' && Number.isFinite(v));
    const hasPrevOpex = Object.values(opexBreak).some(v => typeof v === 'number' && Number.isFinite(v));

    const salesRevenue = inc.revenue ?? 0;
    const costOfSales = inc.costOfSales ?? 0;
    const operatingExpenses = inc.operatingExpenses ?? 0;
    const financeCost = inc.financeCost ?? 0;
    const taxExpense = inc.taxExpense ?? 0;
    const pbt =
      inc.profitBeforeTax ??
      (inc.netProfit !== undefined ? r2(inc.netProfit + taxExpense) : undefined);
    const netProfit =
      inc.netProfit ??
      (pbt !== undefined ? r2(pbt - taxExpense) : 0);
    const taxRate =
      pbt !== undefined && pbt > 0 && inc.taxExpense !== undefined
        ? Math.max(0, Math.min(100, r2((inc.taxExpense / pbt) * 100)))
        : 25;

    const fixedAssetsGross = fa.costClosing ?? bs.propertyPlantEquipment ?? 0;
    const fixedAssetsAdditions =
      fa.additions ?? (cf.purchasePPE !== undefined ? Math.max(0, -cf.purchasePPE) : 0);
    const fixedAssetsDisposals = fa.disposals ?? (cf.salePPE !== undefined ? Math.max(0, cf.salePPE) : 0);
    const depCharge = fa.depCharge ?? inc.depreciationExpense ?? 0;
    const depRate =
      fa.depRate ??
      (fixedAssetsGross > 0 && depCharge > 0
        ? Math.max(0, r2((depCharge / Math.max(1, ((fa.costOpening ?? fixedAssetsGross) + fixedAssetsGross) / 2)) * 100))
        : 10);

    const repaymentOfBorrowings =
      cf.repaymentOfBorrowings ??
      (cf.financingRepaymentBorrowings !== undefined ? Math.abs(cf.financingRepaymentBorrowings) : 0);
    const financingRepaymentBorrowings =
      cf.financingRepaymentBorrowings ??
      (cf.repaymentOfBorrowings !== undefined ? -Math.abs(cf.repaymentOfBorrowings) : 0);
    const financingProceedsBorrowings = cf.financingProceedsBorrowings ?? 0;
    const financingProceedsShares = cf.financingProceedsShares ?? eq.shareCapitalIssued ?? 0;
    const dividendsPaid =
      eq.dividendsPaid ??
      (cf.financingDividendsPaid !== undefined ? Math.abs(cf.financingDividendsPaid) : 0);

    const shareCapitalVal =
      bs.shareCapital ??
      eq.closingShareCapital ??
      eq.openingShareCapital ??
      (bs.retainedEarnings === undefined && bs.reserves === undefined ? bs.totalEquity : undefined) ??
      0;

    const cashAndEquivalentsBS = bs.cashAndEquivalents ?? cf.closingCashCalculated ?? 0;

    const yearInput: YearDataInput = {
      year: yr,
      isProjected,
      isUploadedExcelData: true,
      salesRevenue,
      costOfSales,
      operatingExpenses,
      depreciationRate: depRate,
      financeCost,
      taxRate,
      netProfit,
      cashAndEquivalentsBS,
      tradeReceivables: bs.tradeReceivables ?? 0,
      otherReceivables: bs.otherReceivables ?? 0,
      closingInventory: bs.closingInventory ?? 0,
      otherCurrentAssets: bs.otherCurrentAssets ?? 0,
      fixedAssetsGross,
      fixedAssetsAdditions,
      fixedAssetsDisposals,
      intangibleAssets: bs.intangibleAssets ?? 0,
      otherNonCurrentAssets: bs.otherNonCurrentAssets ?? 0,
      tradePayables: bs.tradePayables ?? 0,
      otherPayables: bs.otherPayables ?? 0,
      shortTermBorrowings: bs.shortTermBorrowings ?? 0,
      longTermBorrowings: bs.longTermBorrowings ?? 0,
      shareCapital: shareCapitalVal,
      retainedEarningsOpening: eq.openingRetainedEarnings ?? bs.retainedEarnings ?? 0,
      reservesOpening: eq.openingReserves ?? bs.reserves ?? 0,
      dividendsPaid,
      financingProceedsShares,
      financingProceedsBorrowings,
      repaymentOfBorrowings,
      financingRepaymentBorrowings,
      cashFlowFromFinancing: cf.netCashFromFinancing ?? 0,
      authorizedAdditionalBorrowings:
        financingProceedsBorrowings > 0 ? financingProceedsBorrowings : undefined,
    };

    if (isProjected) {
      delete nextHistoricalYearsStore[yr];
      nextCustomProjectedOverrides[yr] = yearInput;
    } else {
      delete nextCustomProjectedOverrides[yr];
      nextHistoricalYearsStore[yr] = yearInput;
    }

    // Populate exact Income Statement overrides (preventing synthetic interestIncome / tax / cost estimation)
    if (hasIS) {
      STANDARD_INCOME_KEYS.forEach(k => {
        const val = inc[k];
        if (typeof val === 'number' && Number.isFinite(val)) {
          setOverride(nextCellOverrides, 'income', k, yr, val);
        } else if (
          k === 'costOfSales' ||
          k === 'operatingExpenses' ||
          k === 'depreciationExpense' ||
          k === 'interestIncome' ||
          k === 'financeCost' ||
          k === 'taxExpense'
        ) {
          setOverride(nextCellOverrides, 'income', k, yr, 0);
        }
      });
    }

    // Previous Format Operating Expense Breakdown
    if (hasPrevOpex) {
      setOverride(nextCellOverrides, 'prev', 'hasOpexBreakdown', yr, 1);
      PREVIOUS_OPEX_KEYS.forEach(k => {
        const val = opexBreak[k];
        setOverride(
          nextCellOverrides,
          'prev',
          k,
          yr,
          typeof val === 'number' && Number.isFinite(val) ? val : 0
        );
      });
    }

    // Balance Sheet overrides (preventing synthetic plugs / tax payable / equity defaults)
    if (hasBS) {
      STANDARD_BS_KEYS.forEach(k => {
        const val = bs[k];
        if (typeof val === 'number' && Number.isFinite(val)) {
          setOverride(nextCellOverrides, 'bs', k, yr, val);
        } else if (k === 'shareCapital' && bs.retainedEarnings === undefined && bs.reserves === undefined && typeof bs.totalEquity === 'number') {
          setOverride(nextCellOverrides, 'bs', 'shareCapital', yr, bs.totalEquity);
        } else {
          setOverride(nextCellOverrides, 'bs', k, yr, 0);
        }
      });
      STANDARD_BS_SUBTOTAL_KEYS.forEach(k => {
        const val = bs[k];
        if (typeof val === 'number' && Number.isFinite(val)) {
          setOverride(nextCellOverrides, 'bs', k, yr, val);
        }
      });
    }

    // Fixed Assets Schedule overrides
    if (hasFA) {
      if (typeof fa.costOpening === 'number') setOverride(nextCellOverrides, 'fa_total', 'costOpening', yr, fa.costOpening);
      if (typeof fa.additions === 'number') setOverride(nextCellOverrides, 'fa_total', 'additions', yr, fa.additions);
      if (typeof fa.disposals === 'number') setOverride(nextCellOverrides, 'fa_total', 'disposals', yr, fa.disposals);
      if (typeof fa.costClosing === 'number') setOverride(nextCellOverrides, 'fa_total', 'costClosing', yr, fa.costClosing);
      if (typeof fa.depOpening === 'number') setOverride(nextCellOverrides, 'fa_total', 'depOpening', yr, fa.depOpening);
      if (typeof fa.depCharge === 'number') setOverride(nextCellOverrides, 'fa_total', 'depCharge', yr, fa.depCharge);
      if (typeof fa.depDisposals === 'number') setOverride(nextCellOverrides, 'fa_total', 'depDisposals', yr, fa.depDisposals);
      if (typeof fa.depClosing === 'number') setOverride(nextCellOverrides, 'fa_total', 'depClosing', yr, fa.depClosing);
      if (typeof fa.netBookValue === 'number') {
        setOverride(nextCellOverrides, 'fa_total', 'netBookValue', yr, fa.netBookValue);
      } else if (typeof bs.propertyPlantEquipment === 'number') {
        setOverride(nextCellOverrides, 'fa_total', 'netBookValue', yr, bs.propertyPlantEquipment);
      }
    } else if (hasBS && typeof bs.propertyPlantEquipment === 'number') {
      const nbv = bs.propertyPlantEquipment;
      const dep = typeof inc.depreciationExpense === 'number' ? inc.depreciationExpense : 0;
      setOverride(nextCellOverrides, 'fa_total', 'netBookValue', yr, nbv);
      setOverride(nextCellOverrides, 'fa_total', 'costClosing', yr, r2(nbv + dep));
      setOverride(nextCellOverrides, 'fa_total', 'depClosing', yr, dep);
      setOverride(nextCellOverrides, 'fa_total', 'depCharge', yr, dep);
      setOverride(nextCellOverrides, 'fa_total', 'depOpening', yr, 0);
      setOverride(nextCellOverrides, 'fa_total', 'depDisposals', yr, 0);
    }

    // Equity Statement overrides
    if (hasEQ) {
      STANDARD_EQ_KEYS.forEach(k => {
        const val = eq[k];
        if (typeof val === 'number' && Number.isFinite(val)) {
          setOverride(nextCellOverrides, 'eq', k, yr, val);
        } else if (k === 'openingRetainedEarnings' || k === 'closingRetainedEarnings' || k === 'openingReserves' || k === 'closingReserves' || k === 'otherComprehensiveIncome') {
          setOverride(nextCellOverrides, 'eq', k, yr, 0);
        }
      });
    } else if (hasBS) {
      // Prevent default 6500 / 1800 synthetic opening retained earnings & reserves
      if (bs.retainedEarnings === undefined) {
        setOverride(nextCellOverrides, 'eq', 'openingRetainedEarnings', yr, 0);
        setOverride(nextCellOverrides, 'eq', 'closingRetainedEarnings', yr, 0);
      } else {
        setOverride(nextCellOverrides, 'eq', 'closingRetainedEarnings', yr, bs.retainedEarnings);
      }
      if (bs.reserves === undefined) {
        setOverride(nextCellOverrides, 'eq', 'openingReserves', yr, 0);
        setOverride(nextCellOverrides, 'eq', 'closingReserves', yr, 0);
      } else {
        setOverride(nextCellOverrides, 'eq', 'closingReserves', yr, bs.reserves);
      }
      if (typeof bs.shareCapital === 'number') {
        setOverride(nextCellOverrides, 'eq', 'closingShareCapital', yr, bs.shareCapital);
      } else if (typeof bs.totalEquity === 'number' && bs.retainedEarnings === undefined && bs.reserves === undefined) {
        setOverride(nextCellOverrides, 'eq', 'closingShareCapital', yr, bs.totalEquity);
      }
    }

    // Cash Flow Statement overrides (only pin CF lines to exact 0/values if workbook provided a CF statement for this year)
    if (hasCF) {
      STANDARD_CF_KEYS.forEach(k => {
        const val = cf[k];
        if (typeof val === 'number' && Number.isFinite(val)) {
          setOverride(nextCellOverrides, 'cf', k, yr, val);
        } else if (
          k !== 'operatingProfitBeforeWC' &&
          k !== 'cashGeneratedFromOperations' &&
          k !== 'netCashFromOperating' &&
          k !== 'netCashFromInvesting' &&
          k !== 'netCashFromFinancing' &&
          k !== 'netChangeInCash' &&
          k !== 'closingCashCalculated'
        ) {
          setOverride(nextCellOverrides, 'cf', k, yr, 0);
        }
      });
      if (typeof cf.balanceSheetCash === 'number') {
        setOverride(nextCellOverrides, 'cf', 'balanceSheetCash', yr, cf.balanceSheetCash);
      }
    }
  }

  // Determine final selectedHistoricalYears and selectedProjectedYears while retaining period selections
  const {
    uploadedPreviousYears,
    uploadedProjectedYears,
    finalHistoricalYears,
    finalProjectedYears,
  } = computeResolvedPeriodsForUpload({
    includedYears: includedYears.map(y => ({ year: y.data.year, classification: y.classification })),
    periodSyncMode,
    currentAssumptions,
  });

  // In keep_selected mode, if user selected an uploaded year as projected/previous in Period Selection, make sure the uploaded data also follows
  for (const yr of finalHistoricalYears) {
    if (!nextHistoricalYearsStore[yr] && nextCustomProjectedOverrides[yr]?.isUploadedExcelData) {
      nextHistoricalYearsStore[yr] = { ...nextCustomProjectedOverrides[yr], isProjected: false };
    }
  }
  for (const yr of finalProjectedYears) {
    if (!nextCustomProjectedOverrides[yr] && nextHistoricalYearsStore[yr]?.isUploadedExcelData) {
      nextCustomProjectedOverrides[yr] = { ...nextHistoricalYearsStore[yr], isProjected: true };
    }
  }

  // Ensure any generated/placeholder projected years have clean anchors if needed when historical store changes
  const nextAssumptions: ProjectionAssumptions = {
    ...currentAssumptions,
    selectedHistoricalYears: finalHistoricalYears,
    selectedProjectedYears: finalProjectedYears,
    projectedYearsCount: Math.max(1, finalProjectedYears.length),
  };

  // Pre-seed missing projected years only if not already in customProjectedOverrides, using last historical anchor
  const sortedHistInputs = finalHistoricalYears
    .map(y => nextHistoricalYearsStore[y])
    .filter((x): x is YearDataInput => Boolean(x))
    .sort((a, b) => a.year - b.year);
  if (sortedHistInputs.length > 0) {
    const lastHistAnchor = sortedHistInputs[sortedHistInputs.length - 1];
    const autoProj = generateProjectedYears(lastHistAnchor, nextAssumptions);
    // Do NOT put autoProj into customProjectedOverrides unless already uploaded — App generates un-overridden projected years dynamically!
    void autoProj;
  }

  // Register extracted custom line items into statementConfig (replacing any previous custom_excel_ items)
  const nonExcelConfig = currentStatementConfig.filter(item => !item.id.startsWith('custom_excel_'));
  const activeYearsSet = new Set([...finalHistoricalYears, ...finalProjectedYears]);
  const aiSectionMap = new Map(
    (aiReportResult?.customItemSectionOverrides || []).map(o => [o.id, o])
  );
  const excelCustomConfigItems: StatementConfigItem[] = (parsedWorkbook.customItems || []).map((ci, idx) => {
    const id = ci.id.startsWith('custom_excel_') ? ci.id : `custom_excel_${idx}`;
    const aiOverride = aiSectionMap.get(ci.id) || aiSectionMap.get(id);
    const filteredValues: Record<number, number> = {};
    Object.entries(ci.valuesByYear || {}).forEach(([yrStr, val]) => {
      const yr = Number(yrStr);
      if (activeYearsSet.has(yr) && typeof val === 'number' && Number.isFinite(val)) {
        filteredValues[yr] = val;
      }
    });
    return {
      id,
      statement: aiOverride?.statement ?? ci.statement,
      section: aiOverride?.section || ci.section,
      label: ci.label,
      isMandatory: false,
      isVisible: true,
      isCustom: true,
      sign: ci.sign === 'negative' ? 'negative' : 'positive',
      order: 100 + idx,
      customValues: filteredValues,
    };
  });

  return {
    nextCompanyProfile,
    nextAssumptions,
    nextHistoricalYearsStore,
    nextCustomProjectedOverrides,
    nextCellOverrides,
    nextStatementConfig: [...nonExcelConfig, ...excelCustomConfigItems],
    appliedPreviousYears: uploadedPreviousYears,
    appliedProjectedYears: uploadedProjectedYears,
  };
}
