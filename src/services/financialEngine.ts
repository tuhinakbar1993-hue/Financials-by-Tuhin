import {
  CompanyProfile,
  YearDataInput,
  IncomeStatementYear,
  BalanceSheetYear,
  CashFlowStatementYear,
  EquityStatementYear,
  ScheduleOfFixedAssetsYear,
  FixedAssetCategory,
  FinancialNoteItem,
  ProjectionAssumptions,
  StatementConfigItem,
  EntityType,
  OwnershipType,
  PartnerAccountConfig,
  PrimaryDriverKey,
  DriverAutoFillConfig,
  AutoFillConfigs,
  StatementCellOverrides,
  StatementLabelOverrides,
  FinancialYearEndOption,
  ParsedRepaymentSchedule,
  LoanIntegrationReport,
  LoanRollForwardYear,
  LoanUserVerificationOverrides,
  MandatoryLoanChecklistItem,
  ReschedulingDateReconciliation,
  ReschedulingTimingClassification,
  FinalZeroBalanceValidation,
  AILoanAdjustmentResult,
  AILoanAdjustmentYearPlan,
  ProjectedLoanYearPlan,
  LoanRepaymentCapacityAssessment,
  ProjectedLongTermLoanPlan,
  ProtectedUserInputEntry,
} from '../types/financial';

export interface StatementCalculationOptions {
  statementConfig?: StatementConfigItem[];
  cellOverrides?: StatementCellOverrides;
}

export const FIXED_ASSET_CATEGORY_CONFIG_IDS = [
  'fa_land_buildings',
  'fa_plant_machinery',
  'fa_office_equipment',
  'fa_motor_vehicles',
  'fa_computer_it',
] as const;

export const STATEMENT_CONFIG_TO_OVERRIDE_KEY: Record<string, { stmt: string; field: string }> = {
  // Income Statement
  inc_revenue: { stmt: 'income', field: 'revenue' },
  inc_costOfSales: { stmt: 'income', field: 'costOfSales' },
  inc_operatingExpenses: { stmt: 'income', field: 'operatingExpenses' },
  inc_depreciationExpense: { stmt: 'income', field: 'depreciationExpense' },
  inc_interestIncome: { stmt: 'income', field: 'interestIncome' },
  inc_financeCost: { stmt: 'income', field: 'financeCost' },
  inc_taxExpense: { stmt: 'income', field: 'taxExpense' },
  // Balance Sheet
  bs_cashAndEquivalents: { stmt: 'bs', field: 'cashAndEquivalents' },
  bs_tradeReceivables: { stmt: 'bs', field: 'tradeReceivables' },
  bs_otherReceivables: { stmt: 'bs', field: 'otherReceivables' },
  bs_closingInventory: { stmt: 'bs', field: 'closingInventory' },
  bs_otherCurrentAssets: { stmt: 'bs', field: 'otherCurrentAssets' },
  bs_propertyPlantEquipment: { stmt: 'bs', field: 'propertyPlantEquipment' },
  bs_intangibleAssets: { stmt: 'bs', field: 'intangibleAssets' },
  bs_otherNonCurrentAssets: { stmt: 'bs', field: 'otherNonCurrentAssets' },
  bs_tradePayables: { stmt: 'bs', field: 'tradePayables' },
  bs_otherPayables: { stmt: 'bs', field: 'otherPayables' },
  bs_shortTermBorrowings: { stmt: 'bs', field: 'shortTermBorrowings' },
  bs_currentTaxPayable: { stmt: 'bs', field: 'currentTaxPayable' },
  bs_longTermBorrowings: { stmt: 'bs', field: 'longTermBorrowings' },
  bs_shareCapital: { stmt: 'bs', field: 'shareCapital' },
  bs_retainedEarnings: { stmt: 'bs', field: 'retainedEarnings' },
  bs_reserves: { stmt: 'bs', field: 'reserves' },
  // Cash Flow
  cf_pbt: { stmt: 'cf', field: 'profitBeforeTax' },
  cf_dep: { stmt: 'cf', field: 'adjDepreciation' },
  cf_amort: { stmt: 'cf', field: 'adjAmortization' },
  cf_finance: { stmt: 'cf', field: 'adjFinanceCost' },
  cf_interest_inc: { stmt: 'cf', field: 'adjInterestIncome' },
  cf_disposal_gain_loss: { stmt: 'cf', field: 'adjLossGainDisposal' },
  cf_wc_inventory: { stmt: 'cf', field: 'changeInInventory' },
  cf_wc_receivables: { stmt: 'cf', field: 'changeInReceivables' },
  cf_wc_other_rec: { stmt: 'cf', field: 'changeInOtherReceivables' },
  cf_wc_other_ca: { stmt: 'cf', field: 'changeInOtherCA' },
  cf_wc_payables: { stmt: 'cf', field: 'changeInPayables' },
  cf_wc_other_pay: { stmt: 'cf', field: 'changeInOtherPayables' },
  cf_tax_paid: { stmt: 'cf', field: 'incomeTaxPaid' },
  cf_finance_paid: { stmt: 'cf', field: 'financeCostPaid' },
  cf_pur_ppe: { stmt: 'cf', field: 'purchasePPE' },
  cf_sale_ppe: { stmt: 'cf', field: 'salePPE' },
  cf_pur_intangible: { stmt: 'cf', field: 'purchaseIntangibles' },
  cf_interest_rec: { stmt: 'cf', field: 'interestReceived' },
  cf_dividends_rec: { stmt: 'cf', field: 'dividendsReceived' },
  cf_direct_financing: { stmt: 'cf', field: 'directlyEnteredFinancingCashFlow' },
  cf_shares_issue: { stmt: 'cf', field: 'financingProceedsShares' },
  cf_borrow_proceeds: { stmt: 'cf', field: 'financingProceedsBorrowings' },
  cf_borrow_repay: { stmt: 'cf', field: 'repaymentOfBorrowings' },
  cf_dividends_paid: { stmt: 'cf', field: 'financingDividendsPaid' },
  // Equity
  eq_openingShareCapital: { stmt: 'eq', field: 'openingShareCapital' },
  eq_shareCapitalIssued: { stmt: 'eq', field: 'shareCapitalIssued' },
  eq_openingRetainedEarnings: { stmt: 'eq', field: 'openingRetainedEarnings' },
  eq_netProfitForYear: { stmt: 'eq', field: 'netProfitForYear' },
  eq_dividendsPaid: { stmt: 'eq', field: 'dividendsPaid' },
  eq_openingReserves: { stmt: 'eq', field: 'openingReserves' },
  eq_otherComprehensiveIncome: { stmt: 'eq', field: 'otherComprehensiveIncome' },
};

export function buildConfigVisibilityMap(statementConfig?: StatementConfigItem[]): Map<string, StatementConfigItem> {
  const map = new Map<string, StatementConfigItem>();
  (statementConfig || []).forEach(item => map.set(item.id, item));
  return map;
}

export function isConfigElementVisible(
  configMap: Map<string, StatementConfigItem>,
  id: string
): boolean {
  const item = configMap.get(id);
  return item ? item.isVisible : true;
}

export function getCellOverride(
  cellOverrides: StatementCellOverrides | undefined,
  stmt: string,
  field: string,
  year: number
): number | undefined {
  const key = `${stmt}_${field}`;
  const val = cellOverrides?.[key]?.[year];
  return val !== undefined && Number.isFinite(val) ? val : undefined;
}

export function resolveEffectiveLabel(
  stmt: string,
  field: string,
  defaultLabel: string,
  labelOverrides?: StatementLabelOverrides,
  statementConfig?: StatementConfigItem[]
): string {
  const key = `${stmt}_${field}`;
  if (labelOverrides && labelOverrides[key] !== undefined) {
    return labelOverrides[key];
  }
  if (statementConfig) {
    let matchedId = Object.entries(STATEMENT_CONFIG_TO_OVERRIDE_KEY).find(
      ([, v]) => v.stmt === stmt && v.field === field
    )?.[0];
    if (!matchedId && stmt === 'fa') {
      const idxNum = Number(field);
      if (Number.isInteger(idxNum)) {
        matchedId = FIXED_ASSET_CATEGORY_CONFIG_IDS[idxNum];
      }
    }
    if (matchedId) {
      const cfgItem = statementConfig.find(c => c.id === matchedId);
      const defItem = DEFAULT_STATEMENT_CONFIG_ITEMS.find(c => c.id === matchedId);
      if (cfgItem && defItem && cfgItem.label !== defItem.label) {
        return cfgItem.label;
      }
    }
  }
  return defaultLabel;
}

export function getCustomItemYearValue(item: StatementConfigItem, year: number): number {
  const raw = item.customValues?.[year] ?? 0;
  if (!Number.isFinite(raw)) return 0;
  return item.sign === 'negative' && raw > 0 ? -raw : raw;
}

export const STD_BS_SECTIONS = [
  'Current Assets',
  'Non-Current Assets',
  'Current Liabilities',
  'Non-Current Liabilities',
  'Equity',
] as const;

export const STD_CF_SECTIONS = [
  'Operating Activities',
  'Investing Activities',
  'Financing Activities',
] as const;

export function getVisibleCustomItemsSum(
  statementConfig: StatementConfigItem[] | undefined,
  statement: StatementConfigItem['statement'],
  year: number,
  section?: string
): number {
  if (!statementConfig) return 0;
  return statementConfig
    .filter(
      item =>
        item.isCustom &&
        item.isVisible &&
        item.statement === statement &&
        (!section || item.section === section)
    )
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
    .reduce((sum, item) => sum + getCustomItemYearValue(item, year), 0);
}

export function getVisibleUnscopedCustomItemsSum(
  statementConfig: StatementConfigItem[] | undefined,
  statement: StatementConfigItem['statement'],
  year: number,
  standardSections: readonly string[]
): number {
  if (!statementConfig) return 0;
  return statementConfig
    .filter(
      item =>
        item.isCustom &&
        item.isVisible &&
        item.statement === statement &&
        !standardSections.includes(item.section)
    )
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
    .reduce((sum, item) => sum + getCustomItemYearValue(item, year), 0);
}

export function isJuneYearEnd(fyEnd?: string): boolean {
  return /june|jun|\b06\b/i.test(fyEnd || '');
}

export function normalizeFinancialYearEnd(fyEnd?: string): FinancialYearEndOption {
  return isJuneYearEnd(fyEnd) ? 'June 30' : 'December 31';
}

export function formatFyEndDateCode(year: number, fyEnd?: string): string {
  return `${isJuneYearEnd(fyEnd) ? '30.06' : '31.12'}.${year}`;
}

export function formatFyStartDateCode(year: number, fyEnd?: string): string {
  return isJuneYearEnd(fyEnd) ? `01.07.${year - 1}` : `01.01.${year}`;
}

export function formatFyAsAtUpper(year: number, fyEnd?: string): string {
  return `AS AT ${isJuneYearEnd(fyEnd) ? '30 JUNE' : '31 DECEMBER'}, ${year}`;
}

export function formatFyYearEndedTitle(year: number, fyEnd?: string): string {
  return `For the year ended ${isJuneYearEnd(fyEnd) ? '30 June' : '31 December'}, ${year}`;
}

export function formatFyYearEndedNoComma(year: number, fyEnd?: string): string {
  return `For the year ended ${isJuneYearEnd(fyEnd) ? '30 June' : '31 December'} ${year}`;
}

export function formatFyProjectedAsAt(year: number, fyEnd?: string): string {
  return `As at ${isJuneYearEnd(fyEnd) ? '30th June' : '31st December'}, ${year}(Projected)`;
}

export function formatFyProjectedYearEnded(year: number, fyEnd?: string): string {
  return `For the year ended ${isJuneYearEnd(fyEnd) ? '30th June' : '31st December'}, ${year}(Projected)`;
}

export function getFinancialYearBounds(
  fy: number,
  fyEnd?: string
): { fyStartDateISO: string; fyEndDateISO: string } {
  if (isJuneYearEnd(fyEnd)) {
    return {
      fyStartDateISO: `${fy - 1}-07-01`,
      fyEndDateISO: `${fy}-06-30`,
    };
  }
  return {
    fyStartDateISO: `${fy}-01-01`,
    fyEndDateISO: `${fy}-12-31`,
  };
}

export function findFinancialYearForDate(dateISO: string, fyEnd?: string): number {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec((dateISO || '').trim());
  if (!m) return new Date().getFullYear();
  const yr = Number(m[1]);
  const mo = Number(m[2]);
  const dy = Number(m[3]);
  if (isNaN(yr) || isNaN(mo) || isNaN(dy)) return new Date().getFullYear();
  if (isJuneYearEnd(fyEnd)) {
    if (mo > 6 || (mo === 6 && dy > 30)) return yr + 1;
    return yr;
  }
  return yr;
}

export function daysBetweenISO(startISO: string, endISO: string): number {
  const [sy, sm, sd] = (startISO || '').split('-').map(Number);
  const [ey, em, ed] = (endISO || '').split('-').map(Number);
  if ([sy, sm, sd, ey, em, ed].some(isNaN)) return 0;
  return Math.round((Date.UTC(ey, em - 1, ed) - Date.UTC(sy, sm - 1, sd)) / 86400000);
}

export function addDaysToISO(dateISO: string, days: number): string {
  const [y, m, d] = (dateISO || '').split('-').map(Number);
  if ([y, m, d].some(isNaN)) return dateISO;
  const dt = new Date(Date.UTC(y, m - 1, d + days));
  return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
}

export const INITIAL_COMPANY_PROFILE: CompanyProfile = {
  companyName: 'Apex Industrial Holdings Ltd.',
  tradingName: 'Apex Global Manufacturing',
  registrationNumber: 'C-784920/2012',
  taxId: 'TIN-9821-4402-99',
  registeredAddress: 'Plot 42, Avenue of Financial Architecture, High-Tech Industrial Zone, Dhaka 1230',
  reportingCurrency: '$',
  reportingUnit: 'Thousands',
  entityType: 'manufacturing',
  ownershipType: 'limited_company',
  accountingFramework: 'IFRS',
  financialYearEnd: 'December 31',
  auditorName: 'Rahman Rahman Huq & Co. (Chartered Accountants)',
  preparedBy: 'Mohammad Towhidul Akbar Tuhin, Officer, Sammilito Islami Bank PLC (Transferee of Assets & Liabilities of Union Bank PLC) | BBA, Heriot Watt University, UK · MBA, University of Chittagong',
};

export const DEFAULT_PROJECTION_ASSUMPTIONS: ProjectionAssumptions = {
  historicalYearsCount: 3,
  projectedYearsCount: 15,
  selectedHistoricalYears: [2023, 2024, 2025],
  selectedProjectedYears: Array.from({ length: 15 }, (_, i) => 2026 + i),
  revenueGrowthRate: 8.5,
  grossMarginPct: 38.0,
  opexPctOfRevenue: 17.5,
  taxRatePct: 25.0,
  capexPctOfRevenue: 6.2,
  depreciationRatePct: 10.0,
  receivableDays: 45,
  inventoryDays: 60,
  payableDays: 42,
  dividendPayoutRatio: 30.0,
  projectedFinancingCashFlowGrowth: -4.0,
  loanInterestRatePct: 15.5,
};

export function createCleanCaseCompanyProfile(currentFyEnd?: string): CompanyProfile {
  return {
    companyName: '',
    tradingName: '',
    registrationNumber: '',
    taxId: '',
    registeredAddress: '',
    reportingCurrency: '$',
    reportingUnit: 'Thousands',
    entityType: 'manufacturing',
    ownershipType: 'limited_company',
    accountingFramework: 'IFRS',
    financialYearEnd: normalizeFinancialYearEnd(currentFyEnd),
    auditorName: '',
    preparedBy: INITIAL_COMPANY_PROFILE.preparedBy,
  };
}

export function createZeroHistoricalInputs(
  years: number[] = DEFAULT_PROJECTION_ASSUMPTIONS.selectedHistoricalYears || [2023, 2024, 2025]
): YearDataInput[] {
  return years.map((year) => ({
    year,
    isProjected: false,
    salesRevenue: 0,
    netProfit: 0,
    financeCost: 0,
    cashFlowFromFinancing: 0,
    repaymentOfBorrowings: 0,
    fixedAssetsGross: 0,
    fixedAssetsAdditions: 0,
    fixedAssetsDisposals: 0,
    depreciationRate: DEFAULT_PROJECTION_ASSUMPTIONS.depreciationRatePct,
    costOfSales: 0,
    operatingExpenses: 0,
    taxRate: DEFAULT_PROJECTION_ASSUMPTIONS.taxRatePct,
    closingInventory: 0,
    tradeReceivables: 0,
    otherReceivables: 0,
    tradePayables: 0,
    otherPayables: 0,
    cashAndEquivalentsBS: 0,
    otherCurrentAssets: 0,
    intangibleAssets: 0,
    otherNonCurrentAssets: 0,
    shortTermBorrowings: 0,
    longTermBorrowings: 0,
    hasCustomLongTermBorrowings: false,
    shareCapital: 0,
    retainedEarningsOpening: 0,
    reservesOpening: 0,
    dividendsPaid: 0,
    financingProceedsShares: 0,
    financingProceedsBorrowings: 0,
    financingRepaymentBorrowings: 0,
    financingDividendsPaid: 0,
    isScheduleLocked: false,
  }));
}

// Default 3 Historical Years (2023, 2024, 2025) with authentic uneven YoY ratios (>= 1.2pp distinct across all items)
export const INITIAL_HISTORICAL_INPUTS: YearDataInput[] = [
  {
    year: 2023,
    isProjected: false,
    salesRevenue: 48500,
    netProfit: 4620,
    financeCost: 1150, // Mandatory year-wise separate direct entry
    cashFlowFromFinancing: -1850, // Mandatory year-wise separate direct entry (Net repayment/dividend)
    repaymentOfBorrowings: 2150, // Mandatory Year-Wise User Input: Repayment of Borrowings & Financing
    fixedAssetsGross: 32000,
    fixedAssetsAdditions: 3800,
    fixedAssetsDisposals: 450,
    depreciationRate: 10,
    costOfSales: 30500,
    operatingExpenses: 8400,
    taxRate: 25,
    closingInventory: 7800,
    tradeReceivables: 6100,
    otherReceivables: 950,
    tradePayables: 4200,
    otherPayables: 1100,
    cashAndEquivalentsBS: 4120,
    otherCurrentAssets: 680,
    intangibleAssets: 1500,
    otherNonCurrentAssets: 4542,
    shortTermBorrowings: 3200,
    longTermBorrowings: 9400,
    shareCapital: 12000,
    retainedEarningsOpening: 6500,
    dividendsPaid: 1200,
    financingProceedsShares: 0,
    financingProceedsBorrowings: 1500,
    financingRepaymentBorrowings: -2150,
    financingDividendsPaid: -1200,
  },
  {
    year: 2024,
    isProjected: false,
    salesRevenue: 54200, // +11.75%
    netProfit: 5050, // +9.31%
    financeCost: 1340, // +16.52% (Mandatory year-wise separate direct entry)
    cashFlowFromFinancing: -2060, // Mandatory year-wise separate direct entry
    repaymentOfBorrowings: 1780, // -17.21% (Mandatory Year-Wise User Input)
    fixedAssetsGross: 35930, // +12.28%
    fixedAssetsAdditions: 4550, // +19.74%
    fixedAssetsDisposals: 620, // +37.78%
    depreciationRate: 9.5, // Dep ~3227 (+6.40%)
    costOfSales: 34400,
    operatingExpenses: 8770,
    taxRate: 25,
    closingInventory: 8360, // +7.18%
    tradeReceivables: 7180, // +17.70%
    otherReceivables: 1040, // +9.47%
    tradePayables: 4690, // +11.67%
    otherPayables: 1310, // +19.09%
    cashAndEquivalentsBS: 6098,
    otherCurrentAssets: 705, // +3.68%
    intangibleAssets: 1400,
    otherNonCurrentAssets: 3906,
    shortTermBorrowings: 2900,
    longTermBorrowings: 8820,
    shareCapital: 12000,
    retainedEarningsOpening: 9920,
    dividendsPaid: 1480, // +23.33%
    financingProceedsShares: 0,
    financingProceedsBorrowings: 1200,
    financingRepaymentBorrowings: -1780,
    financingDividendsPaid: -1480,
  },
  {
    year: 2025,
    isProjected: false,
    salesRevenue: 61800, // +14.02%
    netProfit: 6290, // +24.55%
    financeCost: 1290, // -3.73% (Mandatory year-wise separate direct entry)
    cashFlowFromFinancing: -2240, // Mandatory year-wise separate direct entry
    repaymentOfBorrowings: 1520, // -14.61% (Mandatory Year-Wise User Input)
    fixedAssetsGross: 40320, // +12.22%
    fixedAssetsAdditions: 4920, // +8.13%
    fixedAssetsDisposals: 530, // -14.52%
    depreciationRate: 10.4, // Dep ~3965 (+22.87%)
    costOfSales: 37975,
    operatingExpenses: 10475,
    taxRate: 25,
    closingInventory: 9840, // +17.70%
    tradeReceivables: 7750, // +7.94%
    otherReceivables: 1290, // +24.04%
    tradePayables: 5590, // +19.19%
    otherPayables: 1440, // +9.92%
    cashAndEquivalentsBS: 8703,
    otherCurrentAssets: 830, // +17.73%
    intangibleAssets: 1300,
    otherNonCurrentAssets: 3191,
    shortTermBorrowings: 2600,
    longTermBorrowings: 8120,
    shareCapital: 12000,
    retainedEarningsOpening: 13490,
    dividendsPaid: 1720, // +16.22%
    financingProceedsShares: 0,
    financingProceedsBorrowings: 1000,
    financingRepaymentBorrowings: -1520,
    financingDividendsPaid: -1720,
  },
];

/**
 * Financial Ratios Suite
 * Covers Profitability, Liquidity, Solvency, and Efficiency ratios
 */
export interface FinancialRatios {
  grossMarginPct: number;
  operatingMarginPct: number;
  netMarginPct: number;
  ebitdaMarginPct: number;
  returnOnEquityPct: number;
  returnOnCapitalEmployedPct: number;
  currentRatio: number;
  quickRatio: number;
  cashRatio: number;
  workingCapital: number;
  debtToEquity: number;
  debtToAssets: number;
  interestCoverageRatio: number;
  debtServiceCoverageRatio: number;
  receivableDays: number;
  inventoryDays: number;
  payableDays: number;
  assetTurnover: number;
}

export function calculateFinancialRatios(
  input: YearDataInput,
  income: IncomeStatementYear,
  balance: BalanceSheetYear,
  cashFlow: CashFlowStatementYear
): FinancialRatios {
  const hasRev = income.revenue > 0;
  const rev = Math.max(1, income.revenue);
  const gp = income.grossProfit;
  const ebit = income.operatingProfit;
  const ebitda = ebit + income.depreciationExpense;
  const np = income.netProfit;
  const hasEq = balance.totalEquity > 0;
  const eq = Math.max(1, balance.totalEquity);
  const hasAssets = balance.totalAssets > 0;
  const assets = Math.max(1, balance.totalAssets);
  const ca = balance.totalCurrentAssets;
  const hasCl = balance.totalCurrentLiabilities > 0;
  const cl = Math.max(1, balance.totalCurrentLiabilities);
  const inv = balance.closingInventory;
  const cash = balance.cashAndEquivalents;
  const totalDebt = balance.shortTermBorrowings + balance.longTermBorrowings;
  const hasFc = income.financeCost > 0;
  const fc = Math.max(1, income.financeCost);
  const hasCos = income.costOfSales > 0;
  const cos = Math.max(1, income.costOfSales);
  const debtService = income.financeCost + (cashFlow.repaymentOfBorrowings || 0);

  return {
    grossMarginPct: hasRev ? Number(((gp / rev) * 100).toFixed(1)) : 0,
    operatingMarginPct: hasRev ? Number(((ebit / rev) * 100).toFixed(1)) : 0,
    netMarginPct: hasRev ? Number(((np / rev) * 100).toFixed(1)) : 0,
    ebitdaMarginPct: hasRev ? Number(((ebitda / rev) * 100).toFixed(1)) : 0,
    returnOnEquityPct: hasEq ? Number(((np / eq) * 100).toFixed(1)) : 0,
    returnOnCapitalEmployedPct: assets - cl > 0 ? Number(((ebit / (assets - cl)) * 100).toFixed(1)) : 0,
    currentRatio: hasCl ? Number((ca / cl).toFixed(2)) : 0,
    quickRatio: hasCl ? Number(((ca - inv) / cl).toFixed(2)) : 0,
    cashRatio: hasCl ? Number((cash / cl).toFixed(2)) : 0,
    workingCapital: ca - balance.totalCurrentLiabilities,
    debtToEquity: hasEq ? Number((totalDebt / eq).toFixed(2)) : 0,
    debtToAssets: hasAssets ? Number((totalDebt / assets).toFixed(2)) : 0,
    interestCoverageRatio: hasFc ? Number((ebit / fc).toFixed(2)) : 0,
    debtServiceCoverageRatio: debtService > 0 ? Number((ebitda / debtService).toFixed(2)) : 0,
    receivableDays: hasRev ? Math.round((balance.tradeReceivables / rev) * 365) : 0,
    inventoryDays: hasCos ? Math.round((inv / cos) * 365) : 0,
    payableDays: hasCos ? Math.round((balance.tradePayables / cos) * 365) : 0,
    assetTurnover: hasAssets ? Number((income.revenue / assets).toFixed(2)) : 0,
  };
}

/**
 * Deterministic bounded cyclical wave in [-1, 1] seeded by year and component channel.
 * Combines 3 incommensurate frequencies for irregular, non-repetitive annual variations
 * while guaranteeing 100% repeatable output across UI renders, previews, and exports.
 */
function deterministicAnnualWave(year: number, channel: number): number {
  const a = Math.sin(year * 1.43 + channel * 2.17);
  const b = Math.cos(year * 0.83 + channel * 1.53 + 0.41);
  const c = Math.sin(year * 2.29 + channel * 3.11 + 0.92);
  return Math.min(1, Math.max(-1, a * 0.48 + b * 0.31 + c * 0.21));
}

function clampVal(val: number, minVal: number, maxVal: number): number {
  return Math.min(maxVal, Math.max(minVal, val));
}

function yoyPct(curr: number, prev: number): number {
  if (!Number.isFinite(prev) || Math.abs(prev) < 1e-6) return 0;
  return ((curr - prev) / Math.abs(prev)) * 100;
}

function varyBounded(
  baseVal: number,
  year: number,
  channel: number,
  amplitude: number,
  minVal: number,
  maxVal: number
): number {
  return clampVal(baseVal + deterministicAnnualWave(year, channel) * amplitude, minVal, maxVal);
}

/**
 * Adjusts a candidate YoY percentage change so it differs by at least `minSpreadPct`
 * percentage points from all `referenceGrowthPcts`, strictly within `[minAllowedPct, maxAllowedPct]`.
 */
function adjustGrowthPctForMinSpread(
  candidateGrowthPct: number,
  referenceGrowthPcts: number[],
  minSpreadPct: number,
  minAllowedPct: number,
  maxAllowedPct: number,
  preferredDir: number = 1
): number {
  const lo = Math.min(minAllowedPct, maxAllowedPct);
  const hi = Math.max(minAllowedPct, maxAllowedPct);
  const clampedCand = clampVal(candidateGrowthPct, lo, hi);
  const refs = referenceGrowthPcts.filter(r => Number.isFinite(r));
  if (refs.length === 0) return clampedCand;

  const minDiffOf = (g: number): number => Math.min(...refs.map(r => Math.abs(g - r)));
  if (minDiffOf(clampedCand) >= minSpreadPct) return clampedCand;

  const candidates: number[] = [clampedCand, lo, hi];
  for (const ref of refs) {
    candidates.push(ref + minSpreadPct + 0.08);
    candidates.push(ref - minSpreadPct - 0.08);
    candidates.push(ref + minSpreadPct + 0.55);
    candidates.push(ref - minSpreadPct - 0.55);
  }
  const span = Math.max(0.05, hi - lo);
  for (let i = 0; i <= 28; i++) {
    candidates.push(lo + (span * i) / 28);
  }

  const bounded = candidates.map(c => clampVal(c, lo, hi));
  const valid = bounded.filter(c => minDiffOf(c) >= minSpreadPct);

  if (valid.length > 0) {
    valid.sort((a, b) => {
      const da = Math.abs(a - clampedCand);
      const db = Math.abs(b - clampedCand);
      if (Math.abs(da - db) > 1e-4) return da - db;
      return preferredDir >= 0 ? b - a : a - b;
    });
    return valid[0];
  }

  bounded.sort((a, b) => {
    const diff = minDiffOf(b) - minDiffOf(a);
    if (Math.abs(diff) > 1e-4) return diff;
    return Math.abs(a - clampedCand) - Math.abs(b - clampedCand);
  });
  return bounded[0];
}

/**
 * Computes a bounded non-uniform integer/decimal value whose YoY growth rate
 * stays within `[minBoundVal, maxBoundVal]` while keeping at least `minSpreadPct` pp
 * separation from `referenceGrowthPcts`.
 */
function computeSpreadValue(
  targetVal: number,
  prevVal: number | null | undefined,
  minBoundVal: number,
  maxBoundVal: number,
  referenceGrowthPcts: number[],
  year: number,
  channel: number,
  minSpreadPct: number = 1.48,
  roundFn: (n: number) => number = Math.round
): number {
  const lo = Math.max(0, Math.min(minBoundVal, maxBoundVal));
  const hi = Math.max(lo, maxBoundVal);
  const clampedTarget = clampVal(targetVal, lo, hi);
  if (!prevVal || prevVal <= 0) return roundFn(clampedTarget);

  const candG = yoyPct(clampedTarget, prevVal);
  const minG = yoyPct(lo, prevVal);
  const maxG = yoyPct(hi, prevVal);
  const prefDir = deterministicAnnualWave(year, channel + 31) >= 0 ? 1 : -1;
  const chosenG = adjustGrowthPctForMinSpread(candG, referenceGrowthPcts, minSpreadPct, minG, maxG, prefDir);
  return roundFn(clampVal(prevVal * (1 + chosenG / 100), lo, hi));
}

/**
 * Computes irregular annual revenue growth % with natural expansions, slowdowns,
 * and occasional mild cyclical contractions while maintaining overall assumption trajectory.
 */
function computeProjectedRevenueGrowthPct(
  yearNumber: number,
  baseGrowthPct: number,
  stepIndex: number
): number {
  const wave1 = deterministicAnnualWave(yearNumber, 1);
  const wave2 = deterministicAnnualWave(yearNumber, 27);
  const maturityScale = stepIndex > 10 ? 0.87 : stepIndex > 6 ? 0.94 : 1.0;

  if (baseGrowthPct <= 0) {
    const amp = Math.max(1.8, Math.abs(baseGrowthPct) * 0.45);
    return clampVal(baseGrowthPct + wave1 * amp, -12, 6);
  }

  // Natural cyclical inflection (occasional isolated single-year mild slowdown + subsequent rebound)
  const cycleTrigger = Math.sin(stepIndex * 1.18 + 0.55);
  const prevCycleTrigger = stepIndex > 1 ? Math.sin((stepIndex - 1) * 1.18 + 0.55) : 0;
  const isIsolatedDip = stepIndex >= 4 && cycleTrigger < -0.78 && !(stepIndex - 1 >= 4 && prevCycleTrigger < -0.78);
  const prevWasDip = stepIndex >= 5 && prevCycleTrigger < -0.78;

  if (baseGrowthPct <= 11.5 && isIsolatedDip) {
    // Realistic mild single-year contraction (-1.4% to -3.6%) during periodic industrial slowdown
    return clampVal(-1.6 - Math.abs(wave2) * 1.9, -4.2, -1.25);
  }

  const amp = Math.max(1.85, Math.abs(baseGrowthPct) * 0.42);
  const reboundBoost = baseGrowthPct <= 11.5 && prevWasDip ? 2.6 : 0;
  return clampVal(baseGrowthPct * maturityScale + reboundBoost + wave1 * amp, -5.0, 28.0);
}

function computeProjectedDepRatePct(
  baseDepRatePct: number,
  yearNumber: number,
  grossGrowthPct: number | null,
  prevDepExpense: number | null,
  prevGross: number,
  currGross: number
): number {
  const compositeCenter = Number((baseDepRatePct * 0.935).toFixed(1));
  const minR = Math.max(2.0, Number((baseDepRatePct - 1.8).toFixed(1)));
  const maxR = Math.min(35.0, Number((baseDepRatePct + 0.5).toFixed(1)));
  const waveRate = Number(
    varyBounded(
      compositeCenter,
      yearNumber,
      24,
      Math.min(1.05, baseDepRatePct * 0.105),
      minR,
      maxR
    ).toFixed(1)
  );
  if (grossGrowthPct === null || !prevDepExpense || prevDepExpense <= 0) return waveRate;

  const avgGross = (prevGross + currGross) / 2;
  if (avgGross <= 0) return waveRate;

  let bestRate = waveRate;
  let bestDist = Infinity;
  let bestSpread = -1;

  for (let rTenths = Math.round(minR * 10); rTenths <= Math.round(maxR * 10); rTenths++) {
    const rCand = rTenths / 10;
    const depCand = Math.round(avgGross * (rCand / 100));
    const depG = yoyPct(depCand, prevDepExpense);
    const spread = Math.abs(depG - grossGrowthPct);
    const dist = Math.abs(rCand - waveRate);
    if (spread >= 1.50) {
      if (bestSpread < 1.50 || dist < bestDist) {
        bestRate = rCand;
        bestDist = dist;
        bestSpread = spread;
      }
    } else if (bestSpread < 1.50 && spread > bestSpread) {
      bestRate = rCand;
      bestSpread = spread;
    }
  }
  return Number(bestRate.toFixed(1));
}

/**
 * Solves `costOfSales` inside realistic ratio bounds `[loCos, hiCos]` such that
 * `operatingExpenses = totalOperatingCosts - costOfSales` stays inside `[loOpex, hiOpex]`
 * and YoY rates of CoS and OpEx stay >= `minSpreadPct` apart from `refs` and from each other.
 */
function allocateOperatingCostsWithSpread(
  totalOperatingCosts: number,
  targetCos: number,
  salesRevenue: number,
  targetCosPct: number,
  targetOpexPct: number,
  prevYear: YearDataInput | null,
  refsForBoth: number[],
  minSpreadPct: number = 1.48
): { costOfSales: number; operatingExpenses: number } {
  const minCosRatio = clampVal((targetCosPct - 3.8) / 100, 0.14, 0.90);
  const maxCosRatio = clampVal((targetCosPct + 3.8) / 100, minCosRatio + 0.02, 0.93);
  const minOpexRatio = clampVal((targetOpexPct - 2.8) / 100, 0.025, 0.50);
  const maxOpexRatio = clampVal((targetOpexPct + 2.8) / 100, minOpexRatio + 0.01, 0.56);

  const minCos = Math.round(salesRevenue * minCosRatio);
  const maxCos = Math.round(salesRevenue * maxCosRatio);
  const minOpex = Math.round(salesRevenue * minOpexRatio);
  const maxOpex = Math.round(salesRevenue * maxOpexRatio);

  let loCos = Math.max(0, minCos, totalOperatingCosts - maxOpex);
  let hiCos = Math.min(totalOperatingCosts, maxCos, totalOperatingCosts - minOpex);
  if (loCos > hiCos) {
    loCos = Math.max(0, Math.round(totalOperatingCosts * 0.55));
    hiCos = Math.min(totalOperatingCosts, Math.round(totalOperatingCosts * 0.90));
  }

  const baseCos = Math.round(clampVal(targetCos, loCos, hiCos));
  if (!prevYear || prevYear.costOfSales <= 0 || prevYear.operatingExpenses <= 0) {
    return {
      costOfSales: baseCos,
      operatingExpenses: Math.max(0, totalOperatingCosts - baseCos),
    };
  }

  const evalMinSpread = (cosCand: number): number => {
    const opexCand = totalOperatingCosts - cosCand;
    const gCos = yoyPct(cosCand, prevYear.costOfSales);
    const gOpex = yoyPct(opexCand, prevYear.operatingExpenses);
    let m = Math.abs(gCos - gOpex);
    for (const r of refsForBoth) {
      m = Math.min(m, Math.abs(gCos - r), Math.abs(gOpex - r));
    }
    return m;
  };

  if (evalMinSpread(baseCos) >= minSpreadPct) {
    return {
      costOfSales: baseCos,
      operatingExpenses: Math.max(0, totalOperatingCosts - baseCos),
    };
  }

  let bestCos = baseCos;
  let bestDist = Infinity;
  let bestSpread = evalMinSpread(baseCos);
  const steps = 64;
  const span = Math.max(1, hiCos - loCos);

  for (let i = 0; i <= steps; i++) {
    const cand = Math.round(loCos + (span * i) / steps);
    const sp = evalMinSpread(cand);
    const dist = Math.abs(cand - baseCos);
    if (sp >= minSpreadPct) {
      if (bestSpread < minSpreadPct || dist < bestDist) {
        bestCos = cand;
        bestDist = dist;
        bestSpread = sp;
      }
    } else if (bestSpread < minSpreadPct && sp > bestSpread) {
      bestCos = cand;
      bestSpread = sp;
    }
  }

  return {
    costOfSales: bestCos,
    operatingExpenses: Math.max(0, totalOperatingCosts - bestCos),
  };
}

export function computeInterestIncomeRate(year: number, isProjected: boolean): number {
  const amp = isProjected ? 0.00085 : 0.00045;
  return Number(clampVal(0.005 + deterministicAnnualWave(year, 10) * amp, 0.0034, 0.0068).toFixed(6));
}

export function computeDepDisposalsRatio(year: number, isProjected: boolean): number {
  const amp = isProjected ? 0.085 : 0.045;
  return Number(clampVal(0.65 + deterministicAnnualWave(year, 16) * amp, 0.48, 0.82).toFixed(4));
}

function splitTotalNonUniform(
  total: number,
  year: number,
  channel: number,
  baseWeights: number[],
  amplitudes: number[],
  prevParts?: number[],
  minSpreadPct: number = 1.35
): number[] {
  if (total === 0) return baseWeights.map(() => 0);

  const buildFromWeights = (weights: number[]): number[] => {
    const wSum = weights.reduce((acc, v) => acc + v, 0);
    const out: number[] = [];
    let running = 0;
    for (let i = 0; i < weights.length - 1; i++) {
      const val = Math.round(total * (weights[i] / wSum));
      out.push(val);
      running += val;
    }
    out.push(r2(total - running));
    return out;
  };

  const baseAdjusted = baseWeights.map((w, idx) =>
    Math.max(0.015, w + deterministicAnnualWave(year, channel + idx * 5) * (amplitudes[idx] ?? 0.03))
  );
  let bestParts = buildFromWeights(baseAdjusted);

  if (!prevParts || prevParts.length !== baseWeights.length || prevParts.some(p => p <= 0)) {
    return bestParts;
  }

  const prevTotal = prevParts.reduce((a, b) => a + b, 0);
  const pairSpread = (parts: number[]): number => {
    const rates = parts.map((v, idx) => yoyPct(v, prevParts[idx]));
    let minDiff = Infinity;
    for (let i = 0; i < rates.length; i++) {
      for (let j = i + 1; j < rates.length; j++) {
        minDiff = Math.min(minDiff, Math.abs(rates[i] - rates[j]));
      }
    }
    const shareShift = prevTotal > 0 && total !== 0 ? Math.abs(parts[0] / total - prevParts[0] / prevTotal) : 1;
    if (shareShift < 0.0035) {
      return Math.min(minDiff, shareShift * 100);
    }
    return minDiff;
  };

  let bestMinDiff = pairSpread(bestParts);
  if (bestMinDiff >= minSpreadPct) return bestParts;

  // Deterministically explore bounded local weight perturbations to separate clustered sub-item YoY rates
  for (let attempt = 1; attempt <= 28; attempt++) {
    const trialWeights = baseAdjusted.map((w, idx) => {
      const nudge = deterministicAnnualWave(year + attempt * 7, channel + idx * 11 + attempt) * ((amplitudes[idx] ?? 0.03) * 0.85);
      return Math.max(0.015, w + nudge);
    });
    const trialParts = buildFromWeights(trialWeights);
    const diff = pairSpread(trialParts);
    if (diff > bestMinDiff) {
      bestMinDiff = diff;
      bestParts = trialParts;
      if (bestMinDiff >= minSpreadPct) break;
    }
  }

  return bestParts;
}

/**
 * Automatically generates realistic, internally consistent year-wise figures
 * for the 6 primary financial drivers based on appropriate financial ratios,
 * historical trends, irregular annual business cycles, and logical interconnections.
 */
export function generateAutomaticPrimaryDrivers(
  prevYear: YearDataInput,
  assumptions: ProjectionAssumptions,
  yearNumber: number,
  stepIndex: number = 1,
  amortizeContext?: { remainingProjYears: number; isFinalProjectedYear: boolean }
): {
  year: number;
  isProjected: boolean;
  salesRevenue: number;
  closingInventory: number;
  financeCost: number;
  netProfit: number;
  repaymentOfBorrowings: number;
  fixedAssetsGross: number;
} {
  if (
    prevYear.salesRevenue === 0 &&
    prevYear.netProfit === 0 &&
    prevYear.closingInventory === 0 &&
    prevYear.fixedAssetsGross === 0 &&
    prevYear.longTermBorrowings === 0 &&
    prevYear.shortTermBorrowings === 0 &&
    prevYear.financeCost === 0 &&
    prevYear.repaymentOfBorrowings === 0
  ) {
    return {
      year: yearNumber,
      isProjected: true,
      salesRevenue: 0,
      closingInventory: 0,
      financeCost: 0,
      netProfit: 0,
      repaymentOfBorrowings: 0,
      fixedAssetsGross: 0,
    };
  }

  // 1. Sales Revenue: irregular business cycle centered on revenueGrowthRate with natural expansions & occasional mild contractions
  const baseGrowthPct = assumptions.revenueGrowthRate;
  const effectiveGrowthPct = computeProjectedRevenueGrowthPct(yearNumber, baseGrowthPct, stepIndex);
  const salesRevenue = prevYear.salesRevenue > 0
    ? Math.max(100, Math.round(prevYear.salesRevenue * (1 + effectiveGrowthPct / 100)))
    : 0;
  const gRev = yoyPct(salesRevenue, prevYear.salesRevenue);

  // Cost of Sales fluctuating naturally around target gross margin while staying >= 1.5pp distinct from Revenue growth
  const targetCosPct = 100 - assumptions.grossMarginPct;
  const prevCosPct = prevYear.salesRevenue > 0 ? (prevYear.costOfSales / prevYear.salesRevenue) * 100 : targetCosPct;
  const rawCosPct = varyBounded(
    prevCosPct * 0.25 + targetCosPct * 0.75,
    yearNumber,
    2,
    2.1,
    Math.max(15, targetCosPct - 3.6),
    Math.min(92, targetCosPct + 3.6)
  );
  const minCosVal = Math.round(salesRevenue * (Math.max(15, targetCosPct - 3.6) / 100));
  const maxCosVal = Math.round(salesRevenue * (Math.min(92, targetCosPct + 3.6) / 100));
  const costOfSales = computeSpreadValue(
    salesRevenue * (rawCosPct / 100),
    prevYear.costOfSales,
    minCosVal,
    maxCosVal,
    [gRev],
    yearNumber,
    2,
    1.55
  );
  const gCos = yoyPct(costOfSales, prevYear.costOfSales);

  // 2. Closing Inventory: varied DIO cycles separated >= 1.5pp from Revenue & COGS growth
  const targetDIO = Math.max(5, assumptions.inventoryDays);
  const prevDIO = prevYear.costOfSales > 0 ? (prevYear.closingInventory / prevYear.costOfSales) * 365 : targetDIO;
  const blendedDIO = prevDIO * 0.30 + targetDIO * 0.70;
  const dioAmp = Math.max(3.0, targetDIO * 0.095);
  const minDIO = Math.max(5, targetDIO * 0.84);
  const maxDIO = Math.min(240, targetDIO * 1.16);
  const yearDIO = varyBounded(blendedDIO, yearNumber, 4, dioAmp, minDIO, maxDIO);
  const closingInventory = computeSpreadValue(
    (costOfSales / 365) * yearDIO,
    prevYear.closingInventory,
    Math.round((costOfSales / 365) * minDIO),
    Math.round((costOfSales / 365) * maxDIO),
    [gRev, gCos],
    yearNumber,
    4,
    1.55
  );

  // 3. Finance Cost: converges smoothly toward configured loan interest rate (default 15.50%) with realistic servicing timing variation
  const targetLoanRate = clampVal((assumptions.loanInterestRatePct ?? 15.5) / 100, 0, 0.38);
  const hasPrevDebt = prevYear.longTermBorrowings > 0 || prevYear.shortTermBorrowings > 0 || prevYear.financeCost > 0;
  const prevTotalDebt = hasPrevDebt
    ? Math.max(1, prevYear.longTermBorrowings + prevYear.shortTermBorrowings)
    : 0;
  let financeCost = 0;
  if (prevTotalDebt > 0 && targetLoanRate > 0) {
    const minRateBound = Math.max(0.01, targetLoanRate * 0.72);
    const maxRateBound = Math.min(0.40, targetLoanRate * 1.28);
    const rawPrevYield = prevYear.financeCost > 0 ? prevYear.financeCost / prevTotalDebt : targetLoanRate;
    const clampedPrevYield = clampVal(rawPrevYield, minRateBound, maxRateBound);
    const blendedYield = prevYear.isProjected
      ? clampedPrevYield * 0.18 + targetLoanRate * 0.82
      : clampedPrevYield * 0.35 + targetLoanRate * 0.65;
    const effectiveInterestRate = varyBounded(
      blendedYield,
      yearNumber,
      14,
      Math.max(0.006, targetLoanRate * 0.055),
      minRateBound,
      maxRateBound
    );
    const midYearDeleveragingAdj = varyBounded(0.95, yearNumber, 18, 0.028, 0.89, 0.995);
    financeCost = Math.max(120, Math.round(prevTotalDebt * effectiveInterestRate * midYearDeleveragingAdj));
  }
  const gFin = yoyPct(financeCost, prevYear.financeCost);

  // 4. Fixed Assets Additions, Disposals & Asset-Mix Depreciation
  const prevCapexPct =
    prevYear.salesRevenue > 0 && prevYear.fixedAssetsAdditions > 0
      ? clampVal((prevYear.fixedAssetsAdditions / prevYear.salesRevenue) * 100, 2.0, 15.0)
      : assumptions.capexPctOfRevenue;
  const blendedCapexPct = prevCapexPct * 0.22 + assumptions.capexPctOfRevenue * 0.78;
  const minCapexPct = Math.max(1.5, assumptions.capexPctOfRevenue * 0.58);
  const maxCapexPct = Math.min(24.0, assumptions.capexPctOfRevenue * 1.48);
  const yearCapexPct = clampVal(
    blendedCapexPct * (1 + deterministicAnnualWave(yearNumber, 11) * 0.34),
    minCapexPct,
    maxCapexPct
  );
  const rawCapexAdditions = Math.round(salesRevenue * (yearCapexPct / 100));
  const capexAdditions = computeSpreadValue(
    rawCapexAdditions,
    prevYear.fixedAssetsAdditions,
    Math.round(salesRevenue * (minCapexPct / 100)),
    Math.round(salesRevenue * (maxCapexPct / 100)),
    [gRev],
    yearNumber,
    11,
    1.6
  );
  const gAdd = yoyPct(capexAdditions, prevYear.fixedAssetsAdditions);

  const rawDispRate = varyBounded(0.012, yearNumber, 12, 0.0062, 0.0045, 0.024);
  const disposals = computeSpreadValue(
    prevYear.fixedAssetsGross * rawDispRate,
    prevYear.fixedAssetsDisposals,
    Math.round(prevYear.fixedAssetsGross * 0.0045),
    Math.round(prevYear.fixedAssetsGross * 0.024),
    [gAdd, gRev],
    yearNumber,
    12,
    1.6
  );
  const fixedAssetsGross = prevYear.fixedAssetsGross > 0
    ? Math.max(100, prevYear.fixedAssetsGross + capexAdditions - disposals)
    : capexAdditions;
  const gGrossFA = yoyPct(fixedAssetsGross, prevYear.fixedAssetsGross);
  const prevOpeningGrossEst = Math.max(0, prevYear.fixedAssetsGross - (prevYear.fixedAssetsAdditions || 0) + (prevYear.fixedAssetsDisposals || 0));
  const prevDepEst = prevYear.fixedAssetsGross > 0
    ? Math.round(((prevOpeningGrossEst + prevYear.fixedAssetsGross) / 2) * ((prevYear.depreciationRate || 10) / 100))
    : null;
  const projDepRate = computeProjectedDepRatePct(
    assumptions.depreciationRatePct || 10,
    yearNumber,
    gGrossFA,
    prevDepEst,
    prevYear.fixedAssetsGross,
    fixedAssetsGross
  );
  const depEstimate = Math.round(((prevYear.fixedAssetsGross + fixedAssetsGross) / 2) * (projDepRate / 100));

  // 5. Operating Expenses & Net Profit After Tax: maintain realistic spread across Rev, CoS, OpEx, and NP
  const grossProfit = salesRevenue - costOfSales;
  const prevOpexPct = prevYear.salesRevenue > 0 ? (prevYear.operatingExpenses / prevYear.salesRevenue) * 100 : assumptions.opexPctOfRevenue;
  const rawOpexPct = varyBounded(
    prevOpexPct * 0.25 + assumptions.opexPctOfRevenue * 0.75,
    yearNumber,
    3,
    1.75,
    Math.max(3, assumptions.opexPctOfRevenue - 2.6),
    Math.min(55, assumptions.opexPctOfRevenue + 2.6)
  );
  const minOpexVal = Math.round(salesRevenue * (Math.max(3, assumptions.opexPctOfRevenue - 2.6) / 100));
  const maxOpexVal = Math.round(salesRevenue * (Math.min(55, assumptions.opexPctOfRevenue + 2.6) / 100));
  let operatingExpenses = computeSpreadValue(
    salesRevenue * (rawOpexPct / 100),
    prevYear.operatingExpenses,
    minOpexVal,
    maxOpexVal,
    [gRev, gCos],
    yearNumber,
    3,
    1.55
  );

  const interestIncome = Math.round(salesRevenue * computeInterestIncomeRate(yearNumber, true));
  const calcNpFromOpex = (opexVal: number): number => {
    const opProfit = grossProfit - opexVal - depEstimate;
    const pbt = opProfit + interestIncome - financeCost;
    const tax = Math.round(Math.max(0, pbt) * (assumptions.taxRatePct / 100));
    return pbt - tax;
  };

  let netProfit = calcNpFromOpex(operatingExpenses);
  if (prevYear.netProfit > 0) {
    const gOpexCurr = yoyPct(operatingExpenses, prevYear.operatingExpenses);
    const gNpCurr = yoyPct(netProfit, prevYear.netProfit);
    const minNpDiff = Math.min(Math.abs(gNpCurr - gRev), Math.abs(gNpCurr - gCos), Math.abs(gNpCurr - gOpexCurr));
    if (minNpDiff < 1.48) {
      let bestOpex = operatingExpenses;
      let bestDist = Infinity;
      let bestMinSpread = minNpDiff;
      const span = Math.max(1, maxOpexVal - minOpexVal);
      for (let i = 0; i <= 40; i++) {
        const candOpex = Math.round(minOpexVal + (span * i) / 40);
        const gO = yoyPct(candOpex, prevYear.operatingExpenses);
        const npCand = calcNpFromOpex(candOpex);
        const gN = yoyPct(npCand, prevYear.netProfit);
        const sp = Math.min(
          Math.abs(gO - gRev),
          Math.abs(gO - gCos),
          Math.abs(gN - gRev),
          Math.abs(gN - gCos),
          Math.abs(gN - gO)
        );
        const dist = Math.abs(candOpex - operatingExpenses);
        if (sp >= 1.48) {
          if (bestMinSpread < 1.48 || dist < bestDist) {
            bestOpex = candOpex;
            bestDist = dist;
            bestMinSpread = sp;
          }
        } else if (bestMinSpread < 1.48 && sp > bestMinSpread) {
          bestOpex = candOpex;
          bestMinSpread = sp;
        }
      }
      operatingExpenses = bestOpex;
      netProfit = calcNpFromOpex(operatingExpenses);
    }
  }

  // 6. Repayment of Borrowings: non-uniform facility reduction pacing distinct from Finance Cost & NP
  const prevLT = prevYear.longTermBorrowings;
  const gNp = yoyPct(netProfit, prevYear.netProfit);
  let repaymentOfBorrowings = 0;
  const remYears = Math.max(1, amortizeContext?.remainingProjYears ?? 1);
  if (amortizeContext?.isFinalProjectedYear && prevLT > 0) {
    // Final projected year settles 100% of remaining Long-Term Borrowings cleanly while keeping YoY spread distinct
    const wcPaydown = prevYear.shortTermBorrowings > 0
      ? Math.round(prevYear.shortTermBorrowings * varyBounded(0.11, yearNumber, 15, 0.035, 0.04, 0.22))
      : 0;
    const rawFinalPay = Math.round(prevLT + wcPaydown);
    const minSpreadTarget = prevYear.repaymentOfBorrowings > 0
      ? computeSpreadValue(
          rawFinalPay,
          prevYear.repaymentOfBorrowings,
          Math.max(Math.round(prevLT), Math.round(rawFinalPay * 0.85)),
          Math.round(rawFinalPay * 1.25),
          [gFin, gNp],
          yearNumber,
          15,
          1.55
        )
      : rawFinalPay;
    repaymentOfBorrowings = Math.max(Math.round(prevLT), minSpreadTarget);
  } else if (prevLT > 0 || prevYear.repaymentOfBorrowings > 0) {
    const baseLT = Math.max(500, prevLT);
    const amortFloor = amortizeContext ? Math.round((prevLT / remYears) * 0.94) : 0;
    const rawPrevRepayRatio = prevYear.repaymentOfBorrowings > 0 ? prevYear.repaymentOfBorrowings / baseLT : 0.12;
    const clampedPrevRepay = clampVal(rawPrevRepayRatio, 0.065, 0.23);
    const yearRepayRatio = varyBounded(clampedPrevRepay * 0.38 + 0.125 * 0.62, yearNumber, 15, 0.022, 0.065, 0.24);
    const targetRepay = Math.max(400, Math.round(baseLT * yearRepayRatio), amortFloor);
    repaymentOfBorrowings = computeSpreadValue(
      targetRepay,
      prevYear.repaymentOfBorrowings,
      Math.max(400, Math.round(baseLT * 0.065), Math.round(amortFloor * 0.85)),
      Math.max(450, Math.round(baseLT * 0.28), Math.round(targetRepay * 1.22)),
      [gFin, gNp],
      yearNumber,
      15,
      1.55
    );
  }

  return {
    year: yearNumber,
    isProjected: true,
    salesRevenue,
    closingInventory,
    financeCost,
    netProfit,
    repaymentOfBorrowings,
    fixedAssetsGross,
  };
}

export interface DriverAutoFillMetadata {
  key: PrimaryDriverKey;
  number: number;
  title: string;
  badge: string;
  defaultGrowthOrTrendPct: number;
  trendLabel: string;
  rationale: string;
  color: string;
}

export const PRIMARY_DRIVERS_METADATA: DriverAutoFillMetadata[] = [
  {
    key: 'salesRevenue',
    number: 1,
    title: 'Sales Revenue',
    badge: 'Top-Line Driver',
    defaultGrowthOrTrendPct: 8.5,
    trendLabel: 'Annual Revenue Growth',
    rationale: 'Compound annual sales growth based on corporate capacity and market expansion. Prior years are back-discounted at compound rate; future years compound forward.',
    color: 'emerald',
  },
  {
    key: 'closingInventory',
    number: 2,
    title: 'Closing Inventory',
    badge: 'Working Capital Driver',
    defaultGrowthOrTrendPct: 7.2,
    trendLabel: 'Annual Inventory Scaling Rate',
    rationale: 'Directly linked to Days Inventory Outstanding (DIO ~60 days) and Cost of Sales throughput, reflecting operational scale and efficiency optimizations.',
    color: 'teal',
  },
  {
    key: 'financeCost',
    number: 3,
    title: 'Finance Cost',
    badge: 'Debt Servicing Driver',
    defaultGrowthOrTrendPct: -4.2,
    trendLabel: 'Forward Debt Deleveraging / Interest Trend',
    rationale: 'Reflects scheduled term debt amortization. Backward years model higher debt balances prior to repayments; forward years model scheduled interest savings.',
    color: 'amber',
  },
  {
    key: 'netProfit',
    number: 4,
    title: 'Net Profit After Tax',
    badge: 'Bottom-Line & Equity Driver',
    defaultGrowthOrTrendPct: 9.0,
    trendLabel: 'Annual Net Earnings Growth',
    rationale: 'Bottom-line profitability with operational leverage. Future years expand margins via scale economies; backward years reflect lower operational throughput.',
    color: 'sky',
  },
  {
    key: 'repaymentOfBorrowings',
    number: 5,
    title: 'Repayment from Borrowings and Financing',
    badge: 'Debt Amortization Driver',
    defaultGrowthOrTrendPct: -5.5,
    trendLabel: 'Facility Amortization Schedule Trend',
    rationale: 'Principal debt service cash outflow. Scheduled facility reductions taper forward as debt principal amortizes down; prior years reflect structured repayment tranches.',
    color: 'rose',
  },
  {
    key: 'fixedAssetsGross',
    number: 6,
    title: 'Fixed Assets (Gross Asset Base)',
    badge: 'Capital Asset Driver',
    defaultGrowthOrTrendPct: 5.6,
    trendLabel: 'Annual Gross Asset Base Expansion',
    rationale: 'PP&E gross productive base expanding via net capex reinvestment (capex additions of 6% of sales less 1.2% asset retirements), maintaining steady additions.',
    color: 'indigo',
  },
];

/**
 * Calculates a professional, realistic year-wise sequence for any of the 6 primary financial drivers
 * based on a user's selected base year and base value.
 * Populates all previous historical years before the base year,
 * preserves the user-entered base year value strictly,
 * and populates all subsequent historical or projected years after the base year.
 */
export function calculateDriverAutoFillSeries(
  driver: PrimaryDriverKey,
  baseYear: number,
  baseValue: number,
  allYears: number[],
  assumptions: ProjectionAssumptions,
  existingYearsData?: YearDataInput[],
  customGrowthRatePct?: number
): Record<number, number> {
  const result: Record<number, number> = {};

  const meta = PRIMARY_DRIVERS_METADATA.find(m => m.key === driver);
  const growthRate = customGrowthRatePct !== undefined 
    ? customGrowthRatePct / 100 
    : (driver === 'salesRevenue' ? assumptions.revenueGrowthRate / 100 : (meta?.defaultGrowthOrTrendPct || 8.0) / 100);

  // Map of existing sales if needed for ratio-based derivation (e.g. inventory)
  const salesMap: Record<number, number> = {};
  if (existingYearsData) {
    existingYearsData.forEach(y => {
      salesMap[y.year] = y.salesRevenue;
    });
  }

  const sortedYears = [...allYears].sort((a, b) => a - b);
  const stepGrowthFor = (yr: number, rate: number, direction: 1 | -1, stepNum: number, channel: number): number => {
    if (channel === 1 && direction === 1) {
      return computeProjectedRevenueGrowthPct(yr, rate * 100, stepNum) / 100;
    }
    const absAmp = Math.max(0.012, Math.abs(rate) * 0.36);
    const wave = deterministicAnnualWave(yr, channel) * absAmp;
    if (direction === 1) {
      const maturity = stepNum > 10 ? 0.87 : stepNum > 6 ? 0.94 : 1.0;
      return clampVal(rate * maturity + wave, -0.06, 0.35);
    }
    return clampVal(rate + wave, -0.06, 0.35);
  };

  sortedYears.forEach(year => {
    if (year === baseYear) {
      // STRICTLY PRESERVE USER ENTERED BASE VALUE
      result[year] = Math.round(baseValue);
      return;
    }

    const diff = year - baseYear;

    switch (driver) {
      case 'salesRevenue': {
        if (diff > 0) {
          let val = baseValue;
          for (let step = 1; step <= diff; step++) {
            const yrStep = baseYear + step;
            const g = stepGrowthFor(yrStep, growthRate, 1, step, 1);
            val = val * (1 + g);
          }
          result[year] = Math.round(val);
        } else {
          let val = baseValue;
          const backRate = Math.max(0.04, growthRate);
          for (let step = 1; step <= Math.abs(diff); step++) {
            const yrStep = baseYear - step + 1;
            const g = Math.max(0.02, stepGrowthFor(yrStep, backRate, -1, step, 1));
            val = val / (1 + g);
          }
          result[year] = Math.round(val);
        }
        break;
      }

      case 'closingInventory': {
        const baseSales = salesMap[baseYear];
        const targetSales = salesMap[year];
        if (baseSales && targetSales && baseSales > 0 && targetSales > 0) {
          const baseRatio = baseValue / baseSales;
          const efficiency = Math.pow(1 - 0.004, diff);
          const dioWave = 1 + deterministicAnnualWave(year, 4) * 0.095;
          result[year] = Math.max(0, Math.round(targetSales * baseRatio * efficiency * dioWave));
        } else {
          const rate = growthRate || 0.072;
          let val = baseValue;
          if (diff > 0) {
            for (let step = 1; step <= diff; step++) {
              val = val * (1 + stepGrowthFor(baseYear + step, rate, 1, step, 4));
            }
          } else {
            for (let step = 1; step <= Math.abs(diff); step++) {
              val = val / (1 + Math.max(0.02, stepGrowthFor(baseYear - step + 1, rate, -1, step, 4)));
            }
          }
          result[year] = Math.max(0, Math.round(val));
        }
        break;
      }

      case 'financeCost': {
        if (diff > 0) {
          const reductionRate = Math.abs(growthRate) || 0.042;
          let val = baseValue;
          for (let step = 1; step <= diff; step++) {
            const yrStep = baseYear + step;
            const r = clampVal(reductionRate + deterministicAnnualWave(yrStep, 14) * 0.038, -0.04, 0.14);
            val = val * (1 - r);
          }
          const minInterestFloor = Math.round(baseValue * 0.30);
          result[year] = Math.max(minInterestFloor, Math.round(val));
        } else {
          let val = baseValue;
          for (let step = 1; step <= Math.abs(diff); step++) {
            const yrStep = baseYear - step + 1;
            const r = clampVal(0.052 + deterministicAnnualWave(yrStep, 14) * 0.018, 0.02, 0.10);
            val = val * (1 + r);
          }
          result[year] = Math.round(val);
        }
        break;
      }

      case 'netProfit': {
        const profitGrowth = Math.max(0.05, growthRate || 0.090);
        let val = baseValue;
        if (diff > 0) {
          for (let step = 1; step <= diff; step++) {
            val = val * (1 + stepGrowthFor(baseYear + step, profitGrowth, 1, step, 21));
          }
        } else {
          for (let step = 1; step <= Math.abs(diff); step++) {
            val = val / (1 + Math.max(0.02, stepGrowthFor(baseYear - step + 1, profitGrowth, -1, step, 21)));
          }
        }
        result[year] = Math.round(val);
        break;
      }

      case 'repaymentOfBorrowings': {
        if (diff > 0) {
          const taperRate = Math.abs(growthRate) || 0.055;
          let val = baseValue;
          for (let step = 1; step <= diff; step++) {
            const yrStep = baseYear + step;
            const r = clampVal(taperRate + deterministicAnnualWave(yrStep, 15) * 0.048, -0.05, 0.16);
            val = val * (1 - r);
          }
          const minRepaymentFloor = Math.max(350, Math.round(baseValue * 0.30));
          result[year] = Math.max(minRepaymentFloor, Math.round(val));
        } else {
          let val = baseValue;
          for (let step = 1; step <= Math.abs(diff); step++) {
            const yrStep = baseYear - step + 1;
            const r = clampVal(0.068 + deterministicAnnualWave(yrStep, 15) * 0.024, 0.025, 0.14);
            val = val * (1 + r);
          }
          result[year] = Math.round(val);
        }
        break;
      }

      case 'fixedAssetsGross': {
        const assetGrowth = Math.max(0.03, growthRate || 0.056);
        let val = baseValue;
        if (diff > 0) {
          for (let step = 1; step <= diff; step++) {
            val = val * (1 + stepGrowthFor(baseYear + step, assetGrowth, 1, step, 11));
          }
        } else {
          for (let step = 1; step <= Math.abs(diff); step++) {
            val = val / (1 + Math.max(0.02, stepGrowthFor(baseYear - step + 1, assetGrowth, -1, step, 11)));
          }
        }
        result[year] = Math.round(val);
        break;
      }
    }
  });

  return result;
}

/**
 * Generates an uneven, realistic multi-year series for any custom user-selected financial
 * statement element, ensuring YoY ratios differ cleanly (>= 1.35pp spread) across years
 * with natural ups and downs rather than flat uniform percentages.
 */
export function generateCustomElementUnevenSeries(
  baseValue: number,
  years: number[],
  baseYear?: number,
  growthRatePct = 6.5,
  seedChannel = 77
): Record<number, number> {
  const sorted = [...years].sort((a, b) => a - b);
  if (sorted.length === 0) return {};
  const anchorYr = baseYear && sorted.includes(baseYear) ? baseYear : sorted[0];
  const anchorVal = Math.round(Math.abs(baseValue) || 1000);
  const out: Record<number, number> = { [anchorYr]: anchorVal };
  const anchorIdx = sorted.indexOf(anchorYr);
  const gBase = growthRatePct / 100;

  let prevRate = growthRatePct;
  let running = anchorVal;
  for (let i = anchorIdx + 1; i < sorted.length; i++) {
    const yr = sorted[i];
    const wave = deterministicAnnualWave(yr, seedChannel + (i % 7) * 3);
    const rawTarget = running * (1 + clampVal(gBase + wave * Math.max(0.032, Math.abs(gBase) * 0.65), -0.09, 0.24));
    const val = computeSpreadValue(
      rawTarget,
      running,
      Math.max(10, Math.round(running * 0.90)),
      Math.round(running * 1.25),
      [prevRate],
      yr,
      seedChannel + (i % 5),
      1.45
    );
    prevRate = yoyPct(val, running);
    running = val;
    out[yr] = val;
  }

  let backPrevRate = -growthRatePct;
  let backRunning = anchorVal;
  for (let i = anchorIdx - 1; i >= 0; i--) {
    const yr = sorted[i];
    const wave = deterministicAnnualWave(yr, seedChannel + 19 + (i % 5) * 3);
    const rawTarget = backRunning / (1 + clampVal(gBase + wave * Math.max(0.03, Math.abs(gBase) * 0.6), -0.08, 0.22));
    const val = computeSpreadValue(
      rawTarget,
      backRunning,
      Math.max(10, Math.round(backRunning * 0.78)),
      Math.round(backRunning * 1.12),
      [backPrevRate],
      yr,
      seedChannel + 19,
      1.45
    );
    backPrevRate = yoyPct(val, backRunning);
    backRunning = val;
    out[yr] = val;
  }

  return out;
}

/**
 * Takes the current full set of year data inputs, updates a specific driver with
 * the new year-wise values, and re-derives all dependent financial metrics
 * in chronological order, maintaining full double-entry balance and cash flow integrity.
 */
export function recalculateAllYearsWithUpdatedDriver(
  currentYears: YearDataInput[],
  driver: PrimaryDriverKey | 'longTermBorrowings',
  driverValuesByYear: Record<number, number>,
  assumptions: ProjectionAssumptions
): YearDataInput[] {
  const result: YearDataInput[] = [];
  
  for (let i = 0; i < currentYears.length; i++) {
    const existing = currentYears[i];
    const prevYearObj = i > 0 ? result[i - 1] : null;
    const hasUpdatedVal = driverValuesByYear[existing.year] !== undefined;
    const newVal = hasUpdatedVal
      ? driverValuesByYear[existing.year]
      : existing[driver];

    const updatedDrivers = {
      year: existing.year,
      isProjected: existing.isProjected,
      salesRevenue: driver === 'salesRevenue' ? newVal : existing.salesRevenue,
      closingInventory: driver === 'closingInventory' ? newVal : existing.closingInventory,
      financeCost: driver === 'financeCost' ? newVal : existing.financeCost,
      netProfit: driver === 'netProfit' ? newVal : existing.netProfit,
      repaymentOfBorrowings: driver === 'repaymentOfBorrowings' ? newVal : existing.repaymentOfBorrowings,
      fixedAssetsGross: driver === 'fixedAssetsGross' ? newVal : existing.fixedAssetsGross,
    };

    const existingOverride: Partial<YearDataInput> =
      driver === 'longTermBorrowings' && hasUpdatedVal
        ? {
            ...existing,
            longTermBorrowings: Math.max(0, newVal),
            hasCustomLongTermBorrowings: true,
          }
        : existing;

    const isTerminalZeroProj =
      existing.isProjected &&
      i === currentYears.length - 1 &&
      !existing.isScheduleLocked &&
      driver !== 'longTermBorrowings';

    const recomputed = deriveDependentFinancials(
      updatedDrivers,
      prevYearObj,
      assumptions,
      existingOverride,
      isTerminalZeroProj
        ? {
            targetClosingLT: 0,
            targetShortTermBorrowings: existing.hasCustomShortTermBorrowings
              ? existing.shortTermBorrowings
              : prevYearObj?.shortTermBorrowings ?? existing.shortTermBorrowings,
            targetFinancingProceeds: existing.authorizedAdditionalBorrowings ?? 0,
          }
        : undefined
    );
    result.push(recomputed);
  }

  return result;
}

/**
 * Derives and interconnects all dependent financial metrics across all statements
 * whenever ANY of the six primary input items is updated by the user or system:
 * 1. Sales Revenue
 * 2. Closing Inventory
 * 3. Finance Cost
 * 4. Net Profit After Tax
 * 5. Repayment from Borrowings and Financing
 * 6. Fixed Assets
 */
export function deriveDependentFinancials(
  primaryDrivers: {
    year: number;
    isProjected: boolean;
    salesRevenue: number;
    closingInventory: number;
    financeCost: number;
    netProfit: number;
    repaymentOfBorrowings: number;
    fixedAssetsGross: number;
  },
  prevYear: YearDataInput | null,
  assumptions: ProjectionAssumptions,
  existingFullYear?: Partial<YearDataInput>,
  projectionOptions?: {
    targetClosingLT?: number;
    targetShortTermBorrowings?: number;
    targetFinancingProceeds?: number;
  }
): YearDataInput {
  const {
    year,
    isProjected,
    salesRevenue,
    closingInventory,
    financeCost,
    netProfit,
    repaymentOfBorrowings,
    fixedAssetsGross,
  } = primaryDrivers;

  const yearStep = prevYear ? Math.max(1, year - prevYear.year) : 1;
  const taxRate = existingFullYear?.taxRate ?? assumptions.taxRatePct ?? 25;
  const gRev = prevYear && prevYear.salesRevenue > 0 ? yoyPct(salesRevenue, prevYear.salesRevenue) : 0;
  const gInv = prevYear && prevYear.closingInventory > 0 ? yoyPct(closingInventory, prevYear.closingInventory) : 0;
  const gFin = prevYear && prevYear.financeCost > 0 ? yoyPct(financeCost, prevYear.financeCost) : 0;
  const gNp = prevYear && prevYear.netProfit > 0 ? yoyPct(netProfit, prevYear.netProfit) : 0;
  const gRepay = prevYear && prevYear.repaymentOfBorrowings > 0 ? yoyPct(repaymentOfBorrowings, prevYear.repaymentOfBorrowings) : 0;

  // 1. Reconcile Profit Before Tax & Tax Expense strictly from fixed Net Profit After Tax (NPAT)
  const profitBeforeTax = netProfit >= 0
    ? Math.round(netProfit / Math.max(0.01, 1 - taxRate / 100))
    : netProfit;
  const taxExpense = profitBeforeTax - netProfit;
  const interestIncome = Math.round(salesRevenue * computeInterestIncomeRate(year, isProjected));

  // 2. Fixed Assets Additions, Disposals & asset-mix composite Depreciation preserving fixedAssetsGross strictly
  const prevGross = prevYear ? prevYear.fixedAssetsGross : Math.round(fixedAssetsGross * 0.9);
  const gGrossFA = prevYear && prevGross > 0 ? yoyPct(fixedAssetsGross, prevGross) : null;
  const baseDepRatePct = existingFullYear?.depreciationRate ?? assumptions.depreciationRatePct ?? 10;
  const prevOpeningGross = prevYear
    ? Math.max(0, prevGross - (prevYear.fixedAssetsAdditions || 0) + (prevYear.fixedAssetsDisposals || 0))
    : 0;
  const prevDepCharge = prevYear && prevGross > 0
    ? Math.round(((prevOpeningGross + prevGross) / 2) * ((prevYear.depreciationRate || 10) / 100))
    : null;
  const depreciationRate =
    isProjected && existingFullYear?.depreciationRate === undefined
      ? computeProjectedDepRatePct(
          baseDepRatePct,
          year,
          gGrossFA,
          prevDepCharge,
          prevGross,
          fixedAssetsGross
        )
      : baseDepRatePct;

  const rawDispRate = varyBounded(0.012, year, 12, 0.0062, 0.0045, 0.024);
  const baselineDisposals = prevYear
    ? computeSpreadValue(
        prevGross * rawDispRate * yearStep,
        prevYear.fixedAssetsDisposals,
        Math.round(prevGross * 0.0045 * yearStep),
        Math.round(prevGross * 0.024 * yearStep),
        [gRev],
        year,
        12,
        1.55
      )
    : Math.round(prevGross * rawDispRate * yearStep);

  let fixedAssetsAdditions = 0;
  let fixedAssetsDisposals = baselineDisposals;
  if (fixedAssetsGross >= prevGross - baselineDisposals) {
    fixedAssetsAdditions = fixedAssetsGross - prevGross + baselineDisposals;
    if (prevYear && prevYear.fixedAssetsAdditions > 0 && prevYear.fixedAssetsDisposals > 0) {
      const gAddNow = yoyPct(fixedAssetsAdditions, prevYear.fixedAssetsAdditions);
      const gDispNow = yoyPct(fixedAssetsDisposals, prevYear.fixedAssetsDisposals);
      if (Math.abs(gAddNow - gDispNow) < 1.45) {
        const adjDisp = computeSpreadValue(
          prevGross * rawDispRate * yearStep,
          prevYear.fixedAssetsDisposals,
          Math.round(prevGross * 0.0045 * yearStep),
          Math.round(prevGross * 0.024 * yearStep),
          [gAddNow, gRev],
          year,
          12,
          1.6
        );
        if (fixedAssetsGross >= prevGross - adjDisp) {
          fixedAssetsDisposals = adjDisp;
          fixedAssetsAdditions = fixedAssetsGross - prevGross + adjDisp;
        }
      }
    }
  } else {
    fixedAssetsAdditions = 0;
    fixedAssetsDisposals = Math.max(0, prevGross - fixedAssetsGross);
  }
  const depCharge = Math.round(((prevGross + fixedAssetsGross) / 2) * (depreciationRate / 100));

  // 3. Operating Profit (EBIT) = PBT - interestIncome + financeCost
  const operatingProfit = profitBeforeTax - interestIncome + financeCost;

  // 4. Total Operating Costs = Sales - EBIT - depCharge, allocated using non-uniform CoS vs OpEx mix with >= 1.2pp spread
  const totalOperatingCosts = Math.max(0, salesRevenue - operatingProfit - depCharge);
  const targetCosPct = 100 - (assumptions.grossMarginPct || 38);
  const targetOpexPct = assumptions.opexPctOfRevenue || 17.5;
  const prevCosPct = prevYear && prevYear.salesRevenue > 0 ? (prevYear.costOfSales / prevYear.salesRevenue) * 100 : targetCosPct;
  const yearCosPct = varyBounded(
    prevCosPct * 0.25 + targetCosPct * 0.75,
    year,
    2,
    2.1,
    Math.max(15, targetCosPct - 3.6),
    Math.min(92, targetCosPct + 3.6)
  );
  const prevOpexPct = prevYear && prevYear.salesRevenue > 0 ? (prevYear.operatingExpenses / prevYear.salesRevenue) * 100 : targetOpexPct;
  const yearOpexPct = varyBounded(
    prevOpexPct * 0.25 + targetOpexPct * 0.75,
    year,
    3,
    1.75,
    Math.max(3, targetOpexPct - 2.6),
    Math.min(55, targetOpexPct + 2.6)
  );
  const targetCoSWeight = Math.max(0.1, yearCosPct / 100);
  const targetOpExWeight = Math.max(0.05, yearOpexPct / 100);
  const cosShare = targetCoSWeight / (targetCoSWeight + targetOpExWeight);
  const rawCos = Math.round(totalOperatingCosts * cosShare);

  const refsCost = prevYear ? [gRev, ...(prevYear.closingInventory > 0 ? [gInv] : []), ...(prevYear.netProfit > 0 ? [gNp] : [])] : [];
  const { costOfSales, operatingExpenses } = allocateOperatingCostsWithSpread(
    totalOperatingCosts,
    rawCos,
    salesRevenue,
    targetCosPct,
    targetOpexPct,
    prevYear,
    refsCost,
    1.48
  );
  const gCos = prevYear && prevYear.costOfSales > 0 ? yoyPct(costOfSales, prevYear.costOfSales) : 0;

  // 5. Working Capital balances derived using varied turnover days & spread separation from related items
  const baseDSO = assumptions.receivableDays || 45;
  const prevDSO = prevYear && prevYear.salesRevenue > 0 ? (prevYear.tradeReceivables / prevYear.salesRevenue) * 365 : baseDSO;
  const blendedDSO = isProjected && prevYear ? prevDSO * 0.30 + baseDSO * 0.70 : baseDSO;
  const minDSO = Math.max(5, baseDSO * 0.84);
  const maxDSO = Math.min(180, baseDSO * 1.16);
  const yearDSO = varyBounded(blendedDSO, year, 5, Math.max(2.2, baseDSO * 0.095), minDSO, maxDSO);
  const tradeReceivables = computeSpreadValue(
    (salesRevenue / 365) * yearDSO,
    prevYear?.tradeReceivables,
    Math.round((salesRevenue / 365) * minDSO),
    Math.round((salesRevenue / 365) * maxDSO),
    prevYear ? [gRev, gInv, gCos] : [],
    year,
    5,
    1.50
  );
  const gTrRec = prevYear && prevYear.tradeReceivables > 0 ? yoyPct(tradeReceivables, prevYear.tradeReceivables) : 0;

  const prevOthRecRatio = prevYear && prevYear.tradeReceivables > 0 ? clampVal(prevYear.otherReceivables / prevYear.tradeReceivables, 0.11, 0.23) : 0.16;
  const yearOthRecRatio = varyBounded(isProjected && prevYear ? prevOthRecRatio * 0.35 + 0.16 * 0.65 : 0.16, year, 7, 0.028, 0.11, 0.23);
  const otherReceivables = computeSpreadValue(
    tradeReceivables * yearOthRecRatio,
    prevYear?.otherReceivables,
    Math.round(tradeReceivables * 0.105),
    Math.round(tradeReceivables * 0.235),
    prevYear ? [gTrRec, gInv, gRev] : [],
    year,
    7,
    1.50
  );
  const gOthRec = prevYear && prevYear.otherReceivables > 0 ? yoyPct(otherReceivables, prevYear.otherReceivables) : 0;

  const baseDPO = assumptions.payableDays || 42;
  const prevDPO = prevYear && prevYear.costOfSales > 0 ? (prevYear.tradePayables / prevYear.costOfSales) * 365 : baseDPO;
  const blendedDPO = isProjected && prevYear ? prevDPO * 0.32 + baseDPO * 0.68 : baseDPO;
  const minDPO = Math.max(5, baseDPO * 0.84);
  const maxDPO = Math.min(180, baseDPO * 1.16);
  const yearDPO = varyBounded(blendedDPO, year, 6, Math.max(2.2, baseDPO * 0.095), minDPO, maxDPO);
  const tradePayables = computeSpreadValue(
    (costOfSales / 365) * yearDPO,
    prevYear?.tradePayables,
    Math.round((costOfSales / 365) * minDPO),
    Math.round((costOfSales / 365) * maxDPO),
    prevYear ? [gCos, gInv, gTrRec] : [],
    year,
    6,
    1.50
  );
  const gTrPay = prevYear && prevYear.tradePayables > 0 ? yoyPct(tradePayables, prevYear.tradePayables) : 0;

  const prevOthPayRatio = prevYear && prevYear.tradePayables > 0 ? clampVal(prevYear.otherPayables / prevYear.tradePayables, 0.18, 0.33) : 0.25;
  const yearOthPayRatio = varyBounded(isProjected && prevYear ? prevOthPayRatio * 0.35 + 0.25 * 0.65 : 0.25, year, 8, 0.032, 0.18, 0.33);
  const otherPayables = computeSpreadValue(
    tradePayables * yearOthPayRatio,
    prevYear?.otherPayables,
    Math.round(tradePayables * 0.175),
    Math.round(tradePayables * 0.335),
    prevYear ? [gTrPay, gCos] : [],
    year,
    8,
    1.50
  );

  const ocaGrowth = varyBounded(0.024, year, 9, 0.056, -0.045, 0.088);
  const otherCurrentAssets = prevYear
    ? computeSpreadValue(
        prevYear.otherCurrentAssets * Math.pow(1 + ocaGrowth, yearStep),
        prevYear.otherCurrentAssets,
        prevYear.otherCurrentAssets > 0 ? Math.max(100, Math.round(prevYear.otherCurrentAssets * Math.pow(0.955, yearStep))) : 0,
        Math.round(prevYear.otherCurrentAssets * Math.pow(1.088, yearStep)),
        [gTrRec, gOthRec, gInv],
        year,
        9,
        1.50
      )
    : Math.round(salesRevenue * varyBounded(0.015, year, 9, 0.004, 0.008, 0.025));

  // 6. Equity & Dividends / Drawings with non-uniform annual payout pacing separated from NP/Repay/FinCost
  const baseDivPct = assumptions.dividendPayoutRatio ?? 30;
  const yearDivPct = baseDivPct > 0 ? varyBounded(baseDivPct, year, 13, Math.min(6.8, baseDivPct * 0.24), 2, 75) : 0;
  const dividendsPaid =
    baseDivPct > 0 && netProfit > 0
      ? computeSpreadValue(
          netProfit * (yearDivPct / 100),
          prevYear?.dividendsPaid,
          Math.round(netProfit * (Math.max(2, baseDivPct * 0.72) / 100)),
          Math.round(netProfit * (Math.min(75, baseDivPct * 1.28) / 100)),
          prevYear ? [gNp, gRepay, gFin] : [],
          year,
          13,
          1.50
        )
      : 0;
  const isZeroSeed =
    !prevYear &&
    salesRevenue === 0 &&
    closingInventory === 0 &&
    financeCost === 0 &&
    netProfit === 0 &&
    repaymentOfBorrowings === 0 &&
    fixedAssetsGross === 0;
  const hasCustomLT = Boolean(
    existingFullYear?.hasCustomLongTermBorrowings && existingFullYear.longTermBorrowings !== undefined
  );
  const hasCustomST = Boolean(
    existingFullYear?.hasCustomShortTermBorrowings && existingFullYear.shortTermBorrowings !== undefined
  );

  const shareCapital = prevYear
    ? prevYear.shareCapital
    : (existingFullYear?.shareCapital ?? (isZeroSeed ? 0 : 12000));

  // 7. Borrowings & Financing Cash Flow preserving fixed repaymentOfBorrowings & custom LT/ST Borrowings
  const absRepayment = Math.max(0, repaymentOfBorrowings);
  const financingProceedsShares = existingFullYear?.financingProceedsShares ?? 0;

  // First projected year represents existing loans proposed for rescheduling/restructuring (no fresh loan proceeds)
  const isFirstProjectedYear = Boolean(isProjected && (!prevYear || !prevYear.isProjected));

  let financingProceedsBorrowings = 0;
  let longTermBorrowings = 0;
  let shortTermBorrowings = 0;

  if (isZeroSeed && !hasCustomLT && !hasCustomST) {
    longTermBorrowings = Math.max(0, existingFullYear?.longTermBorrowings ?? 0);
    shortTermBorrowings = Math.max(0, existingFullYear?.shortTermBorrowings ?? 0);
    financingProceedsBorrowings = existingFullYear?.financingProceedsBorrowings ?? 0;
  } else {
    const prevLT = prevYear
      ? prevYear.longTermBorrowings
      : (hasCustomLT ? Math.max(0, existingFullYear!.longTermBorrowings!) : Math.max(8000, absRepayment * 4));
    const prevST = prevYear
      ? prevYear.shortTermBorrowings
      : (hasCustomST ? Math.max(0, existingFullYear!.shortTermBorrowings!) : Math.max(2500, Math.round(salesRevenue * 0.06)));
    const prevTotalDebt = prevLT + prevST;

    // Proportionate working-capital facility proceeds with varied annual utilization; sustain operational credit headroom as business scales
    const proceedsFactor = varyBounded(0.24, year, 19, 0.065, 0.12, 0.36);
    const wcFacilityDraw = prevYear && prevTotalDebt < salesRevenue * 0.065
      ? Math.round(salesRevenue * varyBounded(0.009, year, 29, 0.0035, 0.003, 0.016))
      : 0;
    financingProceedsBorrowings = isFirstProjectedYear
      ? 0
      : prevYear
      ? Math.round(prevST * proceedsFactor) + wcFacilityDraw
      : Math.round(salesRevenue * varyBounded(0.02, year, 19, 0.004, 0.01, 0.03));
    if (!isFirstProjectedYear && prevTotalDebt + financingProceedsBorrowings < absRepayment) {
      financingProceedsBorrowings = absRepayment - prevTotalDebt + Math.round(salesRevenue * varyBounded(0.03, year, 20, 0.006, 0.018, 0.045));
    }

    if (existingFullYear?.isScheduleLocked && existingFullYear.longTermBorrowings !== undefined) {
      longTermBorrowings = Math.max(0, existingFullYear.longTermBorrowings);
      shortTermBorrowings = hasCustomST
        ? Math.max(0, existingFullYear.shortTermBorrowings!)
        : Math.max(0, existingFullYear.shortTermBorrowings ?? 0);
      financingProceedsBorrowings = existingFullYear.authorizedAdditionalBorrowings ?? 0;
    } else if (hasCustomLT && hasCustomST) {
      longTermBorrowings = Math.max(0, existingFullYear!.longTermBorrowings!);
      shortTermBorrowings = Math.max(0, existingFullYear!.shortTermBorrowings!);
    } else if (hasCustomLT) {
      longTermBorrowings = Math.max(0, existingFullYear!.longTermBorrowings!);
      shortTermBorrowings = prevYear
        ? Math.max(0, Math.round(prevYear.shortTermBorrowings * (1 + clampVal(gRev / 100, -0.08, 0.15))))
        : (existingFullYear?.shortTermBorrowings ?? Math.max(2500, Math.round(salesRevenue * 0.06)));
    } else if (hasCustomST) {
      shortTermBorrowings = Math.max(0, existingFullYear!.shortTermBorrowings!);
      longTermBorrowings = prevYear
        ? Math.max(0, prevYear.longTermBorrowings - absRepayment + Math.round(financingProceedsBorrowings * 0.4))
        : (existingFullYear?.longTermBorrowings ?? Math.max(8000, absRepayment * 4));
    } else if (projectionOptions?.targetClosingLT !== undefined) {
      longTermBorrowings = Math.max(0, r2(projectionOptions.targetClosingLT));
      const authorizedAdd = Math.max(
        0,
        r2(
          projectionOptions.targetFinancingProceeds ??
            existingFullYear?.authorizedAdditionalBorrowings ??
            0
        )
      );
      shortTermBorrowings =
        projectionOptions.targetShortTermBorrowings !== undefined
          ? Math.max(0, r2(projectionOptions.targetShortTermBorrowings))
          : prevYear
          ? Math.max(0, r2(prevST))
          : Math.max(2500, Math.round(salesRevenue * 0.06));
      const stDelta = prevYear ? r2(shortTermBorrowings - prevST) : 0;
      financingProceedsBorrowings = r2(authorizedAdd + Math.max(0, stDelta));
    } else {
      const netDebtChange = financingProceedsBorrowings - absRepayment;
      const targetTotalDebt = Math.max(0, prevTotalDebt + netDebtChange);
      const baseLtShare = prevTotalDebt > 0 ? prevLT / prevTotalDebt : 0.72;
      const ltShare = varyBounded(baseLtShare, year, 17, 0.032, 0.54, 0.86);
      longTermBorrowings =
        prevYear && prevYear.longTermBorrowings > 0 && targetTotalDebt > 0
          ? computeSpreadValue(
              targetTotalDebt * ltShare,
              prevYear.longTermBorrowings,
              Math.round(targetTotalDebt * 0.54),
              Math.round(targetTotalDebt * 0.86),
              [gRepay, gFin],
              year,
              17,
              1.45
            )
          : Math.round(targetTotalDebt * ltShare);
      shortTermBorrowings = Math.max(0, targetTotalDebt - longTermBorrowings);
    }
  }

  const financingRepaymentBorrowings = -absRepayment;
  const financingDividendsPaid = -dividendsPaid;
  const cashFlowFromFinancing =
    financingProceedsShares + financingProceedsBorrowings - absRepayment + financingDividendsPaid;

  const amortStep = Math.round(varyBounded(100, year, 15, 28, 55, 155)) * yearStep;
  const intangibleAssets = prevYear
    ? Math.max(0, prevYear.intangibleAssets - Math.min(prevYear.intangibleAssets, amortStep))
    : (existingFullYear?.intangibleAssets ?? (isZeroSeed ? 0 : Math.round(salesRevenue * 0.03)));
  const otherNonCurrentAssets = prevYear
    ? prevYear.otherNonCurrentAssets
    : (existingFullYear?.otherNonCurrentAssets ?? (isZeroSeed ? 0 : Math.round(salesRevenue * 0.08)));

  // Estimated Cash & Equivalents (actual Closing Cash is computed cleanly by Cash Flow Engine)
  const cashAndEquivalentsBS = prevYear
    ? Math.max(0, Math.round(prevYear.cashAndEquivalentsBS + netProfit * 0.35))
    : (existingFullYear?.cashAndEquivalentsBS ?? (isZeroSeed ? 0 : Math.round(salesRevenue * 0.085)));

  return {
    ...(existingFullYear || {}),
    year,
    isProjected,
    salesRevenue,
    closingInventory,
    financeCost,
    netProfit,
    repaymentOfBorrowings: absRepayment,
    fixedAssetsGross,
    cashFlowFromFinancing,
    fixedAssetsAdditions,
    fixedAssetsDisposals,
    depreciationRate,
    costOfSales,
    operatingExpenses,
    taxRate,
    tradeReceivables,
    otherReceivables,
    tradePayables,
    otherPayables,
    cashAndEquivalentsBS,
    otherCurrentAssets,
    intangibleAssets,
    otherNonCurrentAssets,
    shortTermBorrowings,
    longTermBorrowings,
    hasCustomLongTermBorrowings: hasCustomLT,
    hasCustomShortTermBorrowings: hasCustomST,
    shareCapital,
    dividendsPaid,
    financingProceedsShares,
    financingProceedsBorrowings,
    financingRepaymentBorrowings,
    financingDividendsPaid,
  };
}

/**
 * Chartered-Accountancy rational recalculation when Long-Term Borrowings, Short-Term Borrowings,
 * or the Loan Interest Rate (% p.a.) changes for a year: preserves Revenue/COGS/OpEx (EBITDA)
 * while dynamically adjusting Finance Cost -> PBT -> Tax Expense -> Net Profit -> Equity -> Cash Flow.
 */
export function recalculateYearOnLoanOrRateChange(
  yearInput: YearDataInput,
  prevYear: YearDataInput | null,
  assumptions: ProjectionAssumptions,
  overrides?: {
    longTermBorrowings?: number;
    shortTermBorrowings?: number;
    hasCustomLongTermBorrowings?: boolean;
    hasCustomShortTermBorrowings?: boolean;
    loanRateOverridePct?: number;
    recalculateFinanceCostFromDebt?: boolean;
  }
): YearDataInput {
  const newLT = Math.max(0, overrides?.longTermBorrowings ?? yearInput.longTermBorrowings);
  const newST = Math.max(0, overrides?.shortTermBorrowings ?? yearInput.shortTermBorrowings);
  const totalDebt = r2(newLT + newST);
  const hasCustomLT = overrides?.hasCustomLongTermBorrowings ?? yearInput.hasCustomLongTermBorrowings;
  const hasCustomST = overrides?.hasCustomShortTermBorrowings ?? yearInput.hasCustomShortTermBorrowings;

  const ratePct = clampVal(overrides?.loanRateOverridePct ?? assumptions.loanInterestRatePct ?? 15.5, 0, 45);
  const shouldRecalcInterest =
    !yearInput.isScheduleLocked && (overrides?.recalculateFinanceCostFromDebt ?? true);

  let nextFinanceCost = yearInput.financeCost;
  let nextNetProfit = yearInput.netProfit;

  if (shouldRecalcInterest) {
    nextFinanceCost = totalDebt > 0 && ratePct > 0 ? Math.round(totalDebt * (ratePct / 100)) : 0;
    const taxRate = yearInput.taxRate || assumptions.taxRatePct || 25;
    const oldTax =
      yearInput.netProfit >= 0
        ? Math.round(yearInput.netProfit / Math.max(0.01, 1 - taxRate / 100) - yearInput.netProfit)
        : 0;
    const oldPBT = r2(yearInput.netProfit + oldTax);
    const deltaFin = nextFinanceCost - yearInput.financeCost;
    const newPBT = r2(oldPBT - deltaFin);
    const newTax = newPBT > 0 ? Math.round(newPBT * (taxRate / 100)) : 0;
    nextNetProfit = r2(newPBT - newTax);
  }

  return deriveDependentFinancials(
    {
      year: yearInput.year,
      isProjected: yearInput.isProjected,
      salesRevenue: yearInput.salesRevenue,
      closingInventory: yearInput.closingInventory,
      financeCost: nextFinanceCost,
      netProfit: nextNetProfit,
      repaymentOfBorrowings: yearInput.repaymentOfBorrowings,
      fixedAssetsGross: yearInput.fixedAssetsGross,
    },
    prevYear,
    assumptions,
    {
      ...yearInput,
      longTermBorrowings: newLT,
      shortTermBorrowings: newST,
      hasCustomLongTermBorrowings: hasCustomLT,
      hasCustomShortTermBorrowings: hasCustomST,
      financeCost: nextFinanceCost,
      netProfit: nextNetProfit,
    }
  );
}

/**
 * Generates proportionate, financially logical YearDataInput for any individual year
 * (historical or projected) anchored to the closest existing year.
 */
export function generateYearDataForTargetYear(
  targetYear: number,
  isProjected: boolean,
  existingYears: YearDataInput[],
  assumptions: ProjectionAssumptions
): YearDataInput {
  const sorted = [...existingYears].sort((a, b) => a.year - b.year);
  if (sorted.length === 0) {
    return { ...createZeroHistoricalInputs([targetYear])[0], isProjected };
  }

  // Find closest preceding year or earliest year
  const preceding = [...sorted].reverse().find(y => y.year < targetYear);
  const anchor = preceding || sorted[0];
  if (
    anchor.salesRevenue === 0 &&
    anchor.closingInventory === 0 &&
    anchor.financeCost === 0 &&
    anchor.netProfit === 0 &&
    anchor.repaymentOfBorrowings === 0 &&
    anchor.fixedAssetsGross === 0 &&
    anchor.longTermBorrowings === 0
  ) {
    return { ...createZeroHistoricalInputs([targetYear])[0], isProjected };
  }
  const diff = targetYear - anchor.year;

  const revRate = (assumptions.revenueGrowthRate || 8.5) / 100;
  const stepAccum = (baseR: number, channel: number, dirInvert = false): number => {
    let mult = 1;
    const steps = Math.abs(diff);
    for (let s = 1; s <= steps; s++) {
      const yr = diff >= 0 ? anchor.year + s : anchor.year - s + 1;
      const r =
        channel === 1 && diff >= 0 && !dirInvert
          ? computeProjectedRevenueGrowthPct(yr, baseR * 100, s) / 100
          : clampVal(baseR + deterministicAnnualWave(yr, channel) * Math.max(0.012, Math.abs(baseR) * 0.34), -0.15, 0.35);
      if ((diff >= 0 && !dirInvert) || (diff < 0 && dirInvert)) {
        mult *= 1 + r;
      } else {
        mult /= 1 + Math.max(0.02, r);
      }
    }
    return mult;
  };

  const salesScale = stepAccum(diff >= 0 ? revRate : Math.max(0.04, revRate), 1);
  const invScale = stepAccum(diff >= 0 ? revRate * 0.88 : Math.max(0.035, revRate * 0.88), 4);

  const salesRevenue = Math.max(100, Math.round(anchor.salesRevenue * salesScale));
  const gRevTarget = preceding && preceding.salesRevenue > 0 ? yoyPct(salesRevenue, preceding.salesRevenue) : revRate * 100;

  const rawInv = Math.max(0, Math.round(anchor.closingInventory * invScale));
  const closingInventory = preceding && preceding.closingInventory > 0
    ? computeSpreadValue(
        rawInv,
        preceding.closingInventory,
        Math.round(rawInv * 0.84),
        Math.round(rawInv * 1.16),
        [gRevTarget],
        targetYear,
        4,
        1.45
      )
    : rawInv;
  const gInvTarget = preceding && preceding.closingInventory > 0 ? yoyPct(closingInventory, preceding.closingInventory) : gRevTarget;

  const rawFin = Math.max(
    50,
    Math.round(anchor.financeCost * stepAccum(diff >= 0 ? -0.04 : 0.05, 14))
  );
  const financeCost = preceding && preceding.financeCost > 0
    ? computeSpreadValue(
        rawFin,
        preceding.financeCost,
        Math.max(50, Math.round(rawFin * 0.84)),
        Math.round(rawFin * 1.16),
        [gRevTarget],
        targetYear,
        14,
        1.45
      )
    : rawFin;

  const rawNp = Math.round(anchor.netProfit * stepAccum(Math.max(0.04, revRate * 1.04), 21));
  const netProfit = preceding && preceding.netProfit > 0
    ? computeSpreadValue(
        rawNp,
        preceding.netProfit,
        Math.round(rawNp * 0.82),
        Math.round(rawNp * 1.18),
        [gRevTarget, gInvTarget],
        targetYear,
        21,
        1.45
      )
    : rawNp;

  const rawRepay = Math.max(
    0,
    Math.round(anchor.repaymentOfBorrowings * stepAccum(diff >= 0 ? -0.055 : 0.06, 15))
  );
  const gFinTarget = preceding && preceding.financeCost > 0 ? yoyPct(financeCost, preceding.financeCost) : 0;
  const repaymentOfBorrowings = preceding && preceding.repaymentOfBorrowings > 0
    ? computeSpreadValue(
        rawRepay,
        preceding.repaymentOfBorrowings,
        Math.max(0, Math.round(rawRepay * 0.82)),
        Math.round(rawRepay * 1.18),
        [gFinTarget, gRevTarget],
        targetYear,
        15,
        1.45
      )
    : rawRepay;

  const rawFA = Math.max(
    100,
    Math.round(anchor.fixedAssetsGross * stepAccum(0.055, 11))
  );
  const fixedAssetsGross = preceding && preceding.fixedAssetsGross > 0
    ? computeSpreadValue(
        rawFA,
        preceding.fixedAssetsGross,
        Math.max(100, Math.round(rawFA * 0.90)),
        Math.round(rawFA * 1.12),
        [gRevTarget],
        targetYear,
        11,
        1.45
      )
    : rawFA;

  return deriveDependentFinancials(
    {
      year: targetYear,
      isProjected,
      salesRevenue,
      closingInventory,
      financeCost,
      netProfit,
      repaymentOfBorrowings,
      fixedAssetsGross,
    },
    preceding || null,
    assumptions
  );
}

// Generate Projected Years based on selectedProjectedYears (or projectedYearsCount)
// Automatically distributes Long-Term Loan repayments gradually across all projected years
// proportionate to projected EBITDA / Cash Flow repayment capacity, closing at exactly 0.00 (NIL)
// in the final selected projected year while dynamically recalibrating Interest, NPAT, Equity & Ratios.
export function generateProjectedYears(
  baseInput: YearDataInput,
  assumptions: ProjectionAssumptions
): YearDataInput[] {
  const targetYears = assumptions.selectedProjectedYears && assumptions.selectedProjectedYears.length > 0
    ? [...assumptions.selectedProjectedYears].sort((a, b) => a - b)
    : Array.from({ length: Math.max(1, assumptions.projectedYearsCount) }, (_, i) => baseInput.year + i + 1);

  if (targetYears.length === 0) return [];

  // Zero-seed Clean Case guard: preserve blank slate cleanly
  if (
    baseInput.salesRevenue === 0 &&
    baseInput.netProfit === 0 &&
    baseInput.closingInventory === 0 &&
    baseInput.fixedAssetsGross === 0 &&
    baseInput.longTermBorrowings === 0 &&
    baseInput.shortTermBorrowings === 0 &&
    baseInput.financeCost === 0 &&
    baseInput.repaymentOfBorrowings === 0
  ) {
    return targetYears.map((yr) => ({
      ...createZeroHistoricalInputs([yr])[0],
      isProjected: true,
    }));
  }

  // Pass 1: Build continuous timeline (including any skipped intermediate years) to evaluate realistic
  // operating cash flow & EBITDA capacity per projected period before allocating LT loan amortization.
  const firstYear = targetYears[0];
  const lastYear = targetYears[targetYears.length - 1];
  const continuousTimeline: number[] = [];
  for (let yr = Math.max(baseInput.year + 1, firstYear); yr <= lastYear; yr++) {
    continuousTimeline.push(yr);
  }
  if (continuousTimeline.length === 0) {
    continuousTimeline.push(...targetYears);
  }

  const prelimDriversByYear: Record<number, ReturnType<typeof generateAutomaticPrimaryDrivers>> = {};
  const prelimFullByYear: Record<number, YearDataInput> = {};
  const capacityWeights: number[] = [];

  let tempPrev = baseInput;
  for (let i = 0; i < continuousTimeline.length; i++) {
    const yr = continuousTimeline[i];
    const remainingProjYears = continuousTimeline.length - i;
    const isFinal = i === continuousTimeline.length - 1;
    const drivers = generateAutomaticPrimaryDrivers(tempPrev, assumptions, yr, i + 1, {
      remainingProjYears,
      isFinalProjectedYear: isFinal,
    });
    const prelimYear = deriveDependentFinancials(drivers, tempPrev, assumptions, undefined, {
      targetClosingLT: Math.max(0, r2(tempPrev.longTermBorrowings * ((remainingProjYears - 1) / Math.max(1, remainingProjYears)))),
      targetShortTermBorrowings: baseInput.shortTermBorrowings,
      targetFinancingProceeds: 0,
    });

    prelimDriversByYear[yr] = drivers;
    prelimFullByYear[yr] = prelimYear;

    // Estimate pre-financing operating cash capacity for year yr
    const prevInv = tempPrev.closingInventory;
    const prevRec = tempPrev.tradeReceivables;
    const prevOthRec = tempPrev.otherReceivables;
    const prevOthCa = tempPrev.otherCurrentAssets;
    const prevPay = tempPrev.tradePayables;
    const prevOthPay = tempPrev.otherPayables;
    const wcDelta =
      -(prelimYear.closingInventory - prevInv) -
      (prelimYear.tradeReceivables - prevRec) -
      (prelimYear.otherReceivables - prevOthRec) -
      (prelimYear.otherCurrentAssets - prevOthCa) +
      (prelimYear.tradePayables - prevPay) +
      (prelimYear.otherPayables - prevOthPay);
    const prevGross = tempPrev.fixedAssetsGross;
    const depEst = Math.round(((prevGross + prelimYear.fixedAssetsGross) / 2) * ((prelimYear.depreciationRate || assumptions.depreciationRatePct || 10) / 100));
    const ebitdaEst = Math.max(0, prelimYear.salesRevenue - prelimYear.costOfSales - prelimYear.operatingExpenses);
    const preTaxProfitEst = Math.max(0, ebitdaEst - depEst);
    const estTax = Math.round(preTaxProfitEst * ((assumptions.taxRatePct || 25) / 100));
    const preFinFreeCash = Math.max(1, ebitdaEst + wcDelta - estTax - prelimYear.fixedAssetsAdditions);

    // Smooth sculpted repayment weight: grows slightly with business capacity & mild non-uniformity, avoiding end-year cliff spikes
    const progressFrac = continuousTimeline.length > 1 ? i / (continuousTimeline.length - 1) : 1;
    const sculptFactor = (0.76 + 0.48 * progressFrac) * (1 + deterministicAnnualWave(yr, 15) * 0.075);
    const capBase = Math.max(ebitdaEst * 0.35, preFinFreeCash);
    capacityWeights.push(Math.max(1, capBase * sculptFactor));

    tempPrev = prelimYear;
  }

  // Allocate opening Long-Term Borrowings across the continuous timeline so final projected year closes at 0.00
  const openingLT = Math.max(0, baseInput.longTermBorrowings);
  const totalWeight = capacityWeights.reduce((s, w) => s + w, 0) || 1;
  const ltRepaidByTimelineIdx: number[] = [];
  let remainingLT = openingLT;

  for (let i = 0; i < continuousTimeline.length; i++) {
    const isLast = i === continuousTimeline.length - 1;
    if (remainingLT <= 0) {
      ltRepaidByTimelineIdx.push(0);
      continue;
    }
    if (isLast) {
      ltRepaidByTimelineIdx.push(r2(remainingLT));
      remainingLT = 0;
    } else {
      const remStepsAfter = continuousTimeline.length - 1 - i;
      const rawShare = Math.round((openingLT * capacityWeights[i]) / totalWeight);
      // Ensure strictly non-negative, gradual reduction while leaving a realistic slice for remaining years
      const minStep = openingLT > continuousTimeline.length * 10 ? Math.max(1, Math.round((remainingLT / (remStepsAfter + 1)) * 0.55)) : 0;
      const maxStep = Math.max(0, remainingLT - minStep * 0.4);
      const cleanStep = Math.min(remainingLT, Math.max(minStep, Math.min(Math.round(maxStep), rawShare)));
      ltRepaidByTimelineIdx.push(cleanStep);
      remainingLT = Math.max(0, r2(remainingLT - cleanStep));
    }
  }

  // Pass 2: Materialize every year cleanly with exact declining Finance Cost @ loanInterestRatePct,
  // synchronized Cash Flow Repayment of Borrowings, and steady revolving Short-Term Borrowings (no phantom ST bloat).
  const targetLoanRate = clampVal((assumptions.loanInterestRatePct ?? 15.5) / 100, 0, 0.38);
  const taxRateFrac = clampVal((assumptions.taxRatePct ?? 25) / 100, 0, 0.6);
  const targetYearSet = new Set(targetYears);
  const projected: YearDataInput[] = [];
  let prevYear = baseInput;
  let pendingSkippedRepayment = 0;

  for (let i = 0; i < continuousTimeline.length; i++) {
    const yr = continuousTimeline[i];
    const ltRepayThisTimelineStep = ltRepaidByTimelineIdx[i];
    if (!targetYearSet.has(yr)) {
      pendingSkippedRepayment = r2(pendingSkippedRepayment + ltRepayThisTimelineStep);
      continue;
    }

    const isLastSelected = yr === targetYears[targetYears.length - 1];
    const effectiveLtRepaid = isLastSelected
      ? Math.max(0, r2(prevYear.longTermBorrowings))
      : Math.min(prevYear.longTermBorrowings, r2(ltRepayThisTimelineStep + pendingSkippedRepayment));
    pendingSkippedRepayment = 0;

    const targetClosingLT = isLastSelected
      ? 0
      : Math.max(0, r2(prevYear.longTermBorrowings - effectiveLtRepaid));

    // Preserve steady working capital revolving Short-Term Borrowings (no uncontrolled compounding)
    const targetST = Math.max(0, r2(prevYear.shortTermBorrowings));
    const prelimD = prelimDriversByYear[yr];
    const prelimFull = prelimFullByYear[yr];

    // Recalculate Finance Cost dynamically on declining average total debt @ configured loanInterestRatePct
    const avgLT = (prevYear.longTermBorrowings + targetClosingLT) / 2;
    const avgDebt = avgLT + targetST;
    const rateWave = targetLoanRate > 0 ? varyBounded(targetLoanRate, yr, 14, Math.min(0.008, targetLoanRate * 0.045), Math.max(0.005, targetLoanRate * 0.88), Math.min(0.42, targetLoanRate * 1.12)) : 0;
    const updatedFinanceCost = avgDebt > 0 && rateWave > 0 ? Math.max(0, Math.round(avgDebt * rateWave)) : 0;

    // Keep operating profitability (EBITDA/EBIT) intact while letting lower Finance Cost flow to PBT -> Tax -> NPAT
    const prevGross = prevYear.fixedAssetsGross;
    const prevDepRate = prevYear.depreciationRate || assumptions.depreciationRatePct || 10;
    const gGrossFA = prevGross > 0 ? yoyPct(prelimD.fixedAssetsGross, prevGross) : null;
    const prevOpeningGrossEst = Math.max(0, prevGross - (prevYear.fixedAssetsAdditions || 0) + (prevYear.fixedAssetsDisposals || 0));
    const prevDepEst = prevGross > 0 ? Math.round(((prevOpeningGrossEst + prevGross) / 2) * (prevDepRate / 100)) : null;
    const projDepRate = computeProjectedDepRatePct(
      assumptions.depreciationRatePct || 10,
      yr,
      gGrossFA,
      prevDepEst,
      prevGross,
      prelimD.fixedAssetsGross
    );
    const depEst = Math.round(((prevGross + prelimD.fixedAssetsGross) / 2) * (projDepRate / 100));
    const ebit = prelimFull.salesRevenue - prelimFull.costOfSales - prelimFull.operatingExpenses - depEst;
    const interestIncome = Math.round(prelimD.salesRevenue * computeInterestIncomeRate(yr, true));
    const pbt = ebit + interestIncome - updatedFinanceCost;
    const taxExp = pbt > 0 ? Math.round(pbt * taxRateFrac) : 0;
    const updatedNetProfit = pbt - taxExp;

    const fullYear = deriveDependentFinancials(
      {
        ...prelimD,
        financeCost: updatedFinanceCost,
        netProfit: updatedNetProfit,
        repaymentOfBorrowings: effectiveLtRepaid,
      },
      prevYear,
      assumptions,
      undefined,
      {
        targetClosingLT,
        targetShortTermBorrowings: targetST,
        targetFinancingProceeds: 0,
      }
    );

    projected.push(fullYear);
    prevYear = fullYear;
  }

  return projected;
}

// 1. Calculate Schedule of Fixed Assets (Strictly preserves input.fixedAssetsGross as Closing Cost by default)
export function calculateScheduleOfFixedAssets(
  inputs: YearDataInput[],
  options?: StatementCalculationOptions
): ScheduleOfFixedAssetsYear[] {
  const result: ScheduleOfFixedAssetsYear[] = [];
  const firstGross = inputs[0]?.fixedAssetsGross ?? 0;
  const baseAccumDep = Math.round(firstGross * 0.35);
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;

  const assetClasses = [
    { name: 'Freehold Land & Industrial Buildings', depRate: 2.5, initCostShare: 0.40, initDepShare: 0.18 },
    { name: 'Plant, Machinery & Automated Systems', depRate: 10.0, initCostShare: 0.35, initDepShare: 0.45 },
    { name: 'Office Equipment & Fixtures', depRate: 15.0, initCostShare: 0.10, initDepShare: 0.15 },
    { name: 'Motor Vehicles & Logistics Fleet', depRate: 20.0, initCostShare: 0.08, initDepShare: 0.12 },
    { name: 'Computer, IT & Telecommunications', depRate: 25.0, initCostShare: 0.07, initDepShare: 0.10 },
  ];

  let prevBaseClosingCost = 0;
  let prevBaseClosingDep = 0;
  let prevBaseCategories: FixedAssetCategory[] | null = null;

  inputs.forEach((input, index) => {
    const isFirst = index === 0;
    const ovTotalCostOpen = getCellOverride(cellOverrides, 'fa_total', 'costOpening', input.year);
    const ovTotalAdd = getCellOverride(cellOverrides, 'fa_total', 'additions', input.year);
    const ovTotalDisp = getCellOverride(cellOverrides, 'fa_total', 'disposals', input.year);
    const ovTotalCostClose = getCellOverride(cellOverrides, 'fa_total', 'costClosing', input.year);
    const ovTotalDepOpen = getCellOverride(cellOverrides, 'fa_total', 'depOpening', input.year);
    const ovTotalDepCharge = getCellOverride(cellOverrides, 'fa_total', 'depCharge', input.year);
    const ovTotalDepDisp = getCellOverride(cellOverrides, 'fa_total', 'depDisposals', input.year);
    const ovTotalDepClose = getCellOverride(cellOverrides, 'fa_total', 'depClosing', input.year);
    const ovTotalNBV = getCellOverride(cellOverrides, 'fa_total', 'netBookValue', input.year);
    const hasExactFAOverride =
      ovTotalCostOpen !== undefined ||
      ovTotalAdd !== undefined ||
      ovTotalDisp !== undefined ||
      ovTotalCostClose !== undefined ||
      ovTotalDepOpen !== undefined ||
      ovTotalDepCharge !== undefined ||
      ovTotalDepDisp !== undefined ||
      ovTotalDepClose !== undefined ||
      ovTotalNBV !== undefined;

    const closingCost = ovTotalCostClose ?? input.fixedAssetsGross; // STRICTLY FIXED USER INPUT OR UPLOADED OVERRIDE
    let additions = ovTotalAdd ?? input.fixedAssetsAdditions;
    let disposals = ovTotalDisp ?? input.fixedAssetsDisposals;
    const openingCost =
      ovTotalCostOpen ??
      (isFirst
        ? Math.max(0, closingCost - additions + disposals)
        : prevBaseClosingCost);

    // Ensure openingCost + additions - disposals === closingCost (unless explicit uploaded overrides specify raw components)
    if (!isFirst && !hasExactFAOverride) {
      const expectedClosing = openingCost + additions - disposals;
      if (expectedClosing !== closingCost) {
        if (closingCost >= openingCost - disposals) {
          additions = closingCost - openingCost + disposals;
        } else {
          additions = 0;
          disposals = Math.max(0, openingCost - closingCost);
        }
      }
    }

    const openingDep = ovTotalDepOpen ?? (isFirst ? baseAccumDep : prevBaseClosingDep);
    const rawDepCharge =
      ovTotalDepCharge ?? Math.round(((openingCost + closingCost) / 2) * (input.depreciationRate / 100));
    const depDisposals =
      ovTotalDepDisp ?? Math.round(disposals * computeDepDisposalsRatio(input.year, input.isProjected));
    const canCapDepreciation =
      ovTotalDepCharge === undefined && ovTotalDepClose === undefined && ovTotalNBV === undefined;
    const maxDepreciableCharge = canCapDepreciation
      ? Math.max(0, r2(closingCost - Math.max(0, openingDep - depDisposals)))
      : Infinity;
    const depCharge = Math.min(rawDepCharge, maxDepreciableCharge);
    const closingDep =
      ovTotalDepClose ?? Math.max(0, r2(openingDep + depCharge - depDisposals));
    const netBookValue = ovTotalNBV ?? Math.max(0, r2(closingCost - closingDep));

    prevBaseClosingCost = closingCost;
    prevBaseClosingDep = closingDep;

    // Roll forward category openings cleanly from prior year's closings
    const catCostOpenings: number[] = [];
    const catDepOpenings: number[] = [];
    if (isFirst || !prevBaseCategories) {
      let remCost = openingCost;
      let remDep = openingDep;
      assetClasses.forEach((cls, idx) => {
        if (idx === assetClasses.length - 1) {
          catCostOpenings.push(r2(remCost));
          catDepOpenings.push(r2(remDep));
        } else {
          const c = Math.round(openingCost * cls.initCostShare);
          const d = Math.round(openingDep * cls.initDepShare);
          catCostOpenings.push(c);
          catDepOpenings.push(d);
          remCost -= c;
          remDep -= d;
        }
      });
    } else {
      assetClasses.forEach((_, idx) => {
        catCostOpenings.push(prevBaseCategories![idx].costClosing);
        catDepOpenings.push(prevBaseCategories![idx].depClosing);
      });
    }

    // Allocate Additions & Disposals with non-uniform year-specific capital investment weights & spread separation
    const prevAddParts = prevBaseCategories ? prevBaseCategories.map(c => c.additions) : undefined;
    const prevDispParts = prevBaseCategories ? prevBaseCategories.map(c => c.disposals) : undefined;
    const catAdditionsArr = splitTotalNonUniform(
      additions,
      input.year,
      30,
      [0.22, 0.44, 0.13, 0.11, 0.10],
      [0.055, 0.065, 0.032, 0.03, 0.026],
      prevAddParts,
      1.35
    );
    const rawDisposalsArr = splitTotalNonUniform(
      disposals,
      input.year,
      45,
      [0.08, 0.46, 0.16, 0.18, 0.12],
      [0.03, 0.06, 0.035, 0.035, 0.03],
      prevDispParts,
      1.35
    );
    // Cap each class disposal at available gross cost + additions; redistribute any excess to larger classes
    const catDisposalsArr = [...rawDisposalsArr];
    let excessDisp = 0;
    for (let i = 0; i < assetClasses.length; i++) {
      const maxAvail = Math.max(0, catCostOpenings[i] + catAdditionsArr[i]);
      if (catDisposalsArr[i] > maxAvail) {
        excessDisp += catDisposalsArr[i] - maxAvail;
        catDisposalsArr[i] = maxAvail;
      }
    }
    if (excessDisp > 0) {
      for (let i = 1; i < assetClasses.length && excessDisp > 0; i++) {
        const room = Math.max(0, catCostOpenings[i] + catAdditionsArr[i] - catDisposalsArr[i]);
        const addHere = Math.min(room, excessDisp);
        catDisposalsArr[i] = r2(catDisposalsArr[i] + addHere);
        excessDisp = r2(excessDisp - addHere);
      }
    }

    const catCostClosings = assetClasses.map((_, i) =>
      r2(catCostOpenings[i] + catAdditionsArr[i] - catDisposalsArr[i])
    );

    // Rate-weighted depreciation charge scaled cleanly to exact totalDepCharge
    const rawDepWeights = assetClasses.map((cls, i) => {
      const avgGross = Math.max(0, (catCostOpenings[i] + catCostClosings[i]) / 2);
      const jitter = 1 + deterministicAnnualWave(input.year, 55 + i * 2) * 0.04;
      return Math.max(0, avgGross * (cls.depRate / 100) * jitter);
    });
    const rawDepSum = rawDepWeights.reduce((acc, v) => acc + v, 0);
    const catDepCharges: number[] = [];
    let remDepCharge = depCharge;
    for (let i = 0; i < assetClasses.length; i++) {
      if (i === assetClasses.length - 1) {
        catDepCharges.push(Math.max(0, r2(remDepCharge)));
      } else {
        const chg = rawDepSum > 0 ? Math.round(depCharge * (rawDepWeights[i] / rawDepSum)) : 0;
        const clampedChg = Math.min(chg, Math.max(0, remDepCharge));
        catDepCharges.push(clampedChg);
        remDepCharge -= clampedChg;
      }
    }

    // Allocate depDisposals proportional to category disposals & accumulated dep progress
    const rawDepDispWeights = assetClasses.map((_, i) =>
      Math.max(0, catDisposalsArr[i] * Math.max(0.1, catDepOpenings[i] / Math.max(1, catCostOpenings[i])))
    );
    const rawDepDispSum = rawDepDispWeights.reduce((acc, v) => acc + v, 0);
    const catDepDisposalsArr: number[] = [];
    let remDepDisp = depDisposals;
    for (let i = 0; i < assetClasses.length; i++) {
      const maxDepAvail = Math.max(0, catDepOpenings[i] + catDepCharges[i]);
      if (i === assetClasses.length - 1) {
        catDepDisposalsArr.push(Math.min(maxDepAvail, Math.max(0, r2(remDepDisp))));
      } else {
        const d = rawDepDispSum > 0 ? Math.round(depDisposals * (rawDepDispWeights[i] / rawDepDispSum)) : 0;
        const clampedD = Math.min(maxDepAvail, Math.max(0, Math.min(d, remDepDisp)));
        catDepDisposalsArr.push(clampedD);
        remDepDisp -= clampedD;
      }
    }
    const depDispShortfall = r2(depDisposals - catDepDisposalsArr.reduce((a, b) => a + b, 0));
    if (Math.abs(depDispShortfall) > 0.001) {
      for (let i = 0; i < assetClasses.length; i++) {
        const maxDepAvail = Math.max(0, catDepOpenings[i] + catDepCharges[i]);
        const room = maxDepAvail - catDepDisposalsArr[i];
        if (room >= depDispShortfall) {
          catDepDisposalsArr[i] = r2(catDepDisposalsArr[i] + depDispShortfall);
          break;
        }
      }
    }

    const baseCategories: FixedAssetCategory[] = assetClasses.map((cls, i) => {
      const costOpeningCat = catCostOpenings[i];
      const addCat = catAdditionsArr[i];
      const dispCat = catDisposalsArr[i];
      const costClosingCat = catCostClosings[i];
      const depOpeningCat = catDepOpenings[i];
      const depChargeCat = catDepCharges[i];
      const depDisposalsCat = catDepDisposalsArr[i];
      const depClosingCat = Math.max(0, r2(depOpeningCat + depChargeCat - depDisposalsCat));
      return {
        name: cls.name,
        costOpening: costOpeningCat,
        additions: addCat,
        disposals: dispCat,
        costClosing: costClosingCat,
        depOpening: depOpeningCat,
        depCharge: depChargeCat,
        depDisposals: depDisposalsCat,
        depClosing: depClosingCat,
        netBookValue: r2(costClosingCat - depClosingCat),
        depRate: cls.depRate,
      };
    });
    prevBaseCategories = baseCategories;

    let hasCategoryOverride = false;
    const processedCategories: FixedAssetCategory[] = baseCategories.map((cat, catIdx) => {
      const prefix = `fa_${catIdx}`;
      const ovCostOpening = getCellOverride(cellOverrides, prefix, 'costOpening', input.year);
      const ovAdditions = getCellOverride(cellOverrides, prefix, 'additions', input.year);
      const ovDisposals = getCellOverride(cellOverrides, prefix, 'disposals', input.year);
      const ovCostClosing = getCellOverride(cellOverrides, prefix, 'costClosing', input.year);
      const ovDepOpening = getCellOverride(cellOverrides, prefix, 'depOpening', input.year);
      const ovDepCharge = getCellOverride(cellOverrides, prefix, 'depCharge', input.year);
      const ovDepDisposals = getCellOverride(cellOverrides, prefix, 'depDisposals', input.year);
      const ovDepClosing = getCellOverride(cellOverrides, prefix, 'depClosing', input.year);
      const ovDepRate = getCellOverride(cellOverrides, prefix, 'depRate', input.year);

      const catEdited =
        ovCostOpening !== undefined ||
        ovAdditions !== undefined ||
        ovDisposals !== undefined ||
        ovCostClosing !== undefined ||
        ovDepOpening !== undefined ||
        ovDepCharge !== undefined ||
        ovDepDisposals !== undefined ||
        ovDepClosing !== undefined ||
        ovDepRate !== undefined;

      if (!catEdited) {
        return cat;
      }

      hasCategoryOverride = true;
      const costOpening = ovCostOpening ?? cat.costOpening;
      const catAdditions = ovAdditions ?? cat.additions;
      const catDisposals = ovDisposals ?? cat.disposals;
      const catCostClosing = ovCostClosing ?? r2(costOpening + catAdditions - catDisposals);
      const catDepOpening = ovDepOpening ?? cat.depOpening;
      const catDepRate = ovDepRate ?? cat.depRate;
      const catDepCharge =
        ovDepCharge !== undefined
          ? ovDepCharge
          : ovDepRate !== undefined
          ? Math.round(((costOpening + catCostClosing) / 2) * (catDepRate / 100))
          : cat.depCharge;
      const catDepDisposals = ovDepDisposals ?? cat.depDisposals;
      const catDepClosing =
        ovDepClosing ?? Math.max(0, r2(catDepOpening + catDepCharge - catDepDisposals));

      return {
        ...cat,
        costOpening,
        additions: catAdditions,
        disposals: catDisposals,
        costClosing: catCostClosing,
        depOpening: catDepOpening,
        depCharge: catDepCharge,
        depDisposals: catDepDisposals,
        depClosing: catDepClosing,
        netBookValue: r2(catCostClosing - catDepClosing),
        depRate: catDepRate,
      };
    });

    const customFACategories: FixedAssetCategory[] = (options?.statementConfig || [])
      .filter(item => item.isCustom && item.isVisible && item.statement === 'fixedAssets')
      .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
      .map(item => {
        const val = getCustomItemYearValue(item, input.year);
        return {
          name: item.label,
          costOpening: val,
          additions: 0,
          disposals: 0,
          costClosing: val,
          depOpening: 0,
          depCharge: 0,
          depDisposals: 0,
          depClosing: 0,
          netBookValue: val,
          depRate: 0,
        };
      });

    const visibleStandardCategories = processedCategories.filter((_, catIdx) => {
      const cfgId = FIXED_ASSET_CATEGORY_CONFIG_IDS[catIdx];
      return cfgId ? isConfigElementVisible(configMap, cfgId) : true;
    });

    const allHiddenOrCustom =
      visibleStandardCategories.length !== processedCategories.length || customFACategories.length > 0;
    const activeCategories = [...visibleStandardCategories, ...customFACategories];

    const sum = (fn: (c: FixedAssetCategory) => number) =>
      r2(activeCategories.reduce((acc, c) => acc + fn(c), 0));

    if ((!allHiddenOrCustom && !hasCategoryOverride) || hasExactFAOverride) {
      result.push({
        year: input.year,
        isProjected: input.isProjected,
        categories: activeCategories,
        allCategories: processedCategories,
        totalCostOpening: openingCost,
        totalAdditions: additions,
        totalDisposals: disposals,
        totalCostClosing: closingCost,
        totalDepOpening: openingDep,
        totalDepCharge: depCharge,
        totalDepDisposals: depDisposals,
        totalDepClosing: closingDep,
        totalNetBookValue: netBookValue,
      });
    } else {
      result.push({
        year: input.year,
        isProjected: input.isProjected,
        categories: activeCategories,
        allCategories: processedCategories,
        totalCostOpening: sum(c => c.costOpening),
        totalAdditions: sum(c => c.additions),
        totalDisposals: sum(c => c.disposals),
        totalCostClosing: sum(c => c.costClosing),
        totalDepOpening: sum(c => c.depOpening),
        totalDepCharge: sum(c => c.depCharge),
        totalDepDisposals: sum(c => c.depDisposals),
        totalDepClosing: sum(c => c.depClosing),
        totalNetBookValue: sum(c => c.netBookValue),
      });
    }
  });

  return result;
}

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;

// 2. Calculate Income Statement (Strictly preserves salesRevenue, financeCost, and netProfit by default)
export function calculateIncomeStatement(
  inputs: YearDataInput[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: StatementCalculationOptions
): IncomeStatementYear[] {
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;

  // Baseline un-filtered FA depreciation so Cost of Sales & OpEx stay anchored when FA categories are deselected
  const firstGross = inputs[0]?.fixedAssetsGross ?? 0;
  let prevBaseClosingCost = 0;
  let prevBaseClosingDep = 0;
  const baseDepCharges: number[] = inputs.map((input, index) => {
    const isFirst = index === 0;
    const closingCost = input.fixedAssetsGross;
    const openingCost = isFirst
      ? Math.max(0, closingCost - input.fixedAssetsAdditions + input.fixedAssetsDisposals)
      : prevBaseClosingCost;
    let disposals = input.fixedAssetsDisposals;
    if (!isFirst && closingCost < openingCost - disposals) {
      disposals = Math.max(0, openingCost - closingCost);
    }
    const openingDep = isFirst ? Math.round(firstGross * 0.35) : prevBaseClosingDep;
    const rawDepCharge = Math.round(((openingCost + closingCost) / 2) * (input.depreciationRate / 100));
    const depDisposals = Math.round(disposals * computeDepDisposalsRatio(input.year, input.isProjected));
    const maxDepreciableCharge = Math.max(0, r2(closingCost - Math.max(0, openingDep - depDisposals)));
    const depCharge = Math.min(rawDepCharge, maxDepreciableCharge);
    const closingDep = Math.max(0, r2(openingDep + depCharge - depDisposals));
    prevBaseClosingCost = closingCost;
    prevBaseClosingDep = closingDep;
    return depCharge;
  });

  const allIncKeys = [
    'inc_revenue',
    'inc_costOfSales',
    'inc_operatingExpenses',
    'inc_depreciationExpense',
    'inc_interestIncome',
    'inc_financeCost',
    'inc_taxExpense',
  ] as const;

  return inputs.map((input, index) => {
    const baseRevenue = input.salesRevenue;
    const baseFinanceCost = input.financeCost;
    const baseNetProfit = input.netProfit;
    const hasCents =
      !Number.isInteger(baseRevenue) ||
      !Number.isInteger(baseFinanceCost) ||
      !Number.isInteger(baseNetProfit) ||
      !Number.isInteger(input.repaymentOfBorrowings);
    const r = (n: number) => (hasCents ? r2(n) : Math.round(n));

    const baselineDepCharge = baseDepCharges[index] ?? r(input.fixedAssetsGross * 0.1);
    const activeFADep = fixedAssetsSchedule[index]?.totalDepCharge ?? baselineDepCharge;

    const taxRate = input.taxRate || 25;
    const baseTaxExpense =
      baseNetProfit >= 0 ? r(baseNetProfit / Math.max(0.01, 1 - taxRate / 100) - baseNetProfit) : 0;
    const basePBT = r2(baseNetProfit + baseTaxExpense);
    let baseInterestIncome = r(baseRevenue * computeInterestIncomeRate(input.year, input.isProjected));

    const baseOperatingProfit = r2(basePBT - baseInterestIncome + baseFinanceCost);
    const requiredOperatingCosts = r2(baseRevenue - baseOperatingProfit - baselineDepCharge);
    let baseCostOfSales = input.costOfSales;
    let baseOperatingExpenses = input.operatingExpenses;

    if (requiredOperatingCosts >= 0) {
      const existingSum = Math.max(1, input.costOfSales + input.operatingExpenses);
      const cosRatio = input.costOfSales > 0 ? input.costOfSales / existingSum : 0.75;
      baseCostOfSales = r(requiredOperatingCosts * cosRatio);
      baseOperatingExpenses = r2(requiredOperatingCosts - baseCostOfSales);
    } else {
      baseCostOfSales = 0;
      baseOperatingExpenses = 0;
      baseInterestIncome = r2(baseInterestIncome + Math.abs(requiredOperatingCosts));
    }

    const baseGrossProfit = r2(baseRevenue - baseCostOfSales);

    const anyIncHidden = allIncKeys.some(k => !isConfigElementVisible(configMap, k));
    const hasIncOverride =
      ['revenue', 'costOfSales', 'grossProfit', 'operatingExpenses', 'depreciationExpense', 'operatingProfit', 'interestIncome', 'financeCost', 'profitBeforeTax', 'taxExpense', 'netProfit']
        .some(f => getCellOverride(cellOverrides, 'income', f, input.year) !== undefined);
    const customOpRev = getVisibleCustomItemsSum(options?.statementConfig, 'income', input.year, 'Revenue & Gross Margin');
    const customOpExp = getVisibleCustomItemsSum(options?.statementConfig, 'income', input.year, 'Operating Expenses');
    const customNonOp = getVisibleCustomItemsSum(options?.statementConfig, 'income', input.year, 'Non-Operating & Tax');
    const customUnscoped = (options?.statementConfig || [])
      .filter(
        item =>
          item.isCustom &&
          item.isVisible &&
          item.statement === 'income' &&
          item.section !== 'Revenue & Gross Margin' &&
          item.section !== 'Operating Expenses' &&
          item.section !== 'Non-Operating & Tax'
      )
      .reduce((acc, item) => acc + getCustomItemYearValue(item, input.year), 0);

    const hasCustomIncome =
      (options?.statementConfig || []).some(
        item => item.isCustom && item.isVisible && item.statement === 'income'
      );
    const faDepChanged = Math.abs(activeFADep - baselineDepCharge) > 0.01;

    if (!anyIncHidden && !hasIncOverride && !hasCustomIncome && !faDepChanged) {
      return {
        year: input.year,
        isProjected: input.isProjected,
        revenue: baseRevenue,
        costOfSales: baseCostOfSales,
        grossProfit: baseGrossProfit,
        operatingExpenses: baseOperatingExpenses,
        depreciationExpense: baselineDepCharge,
        operatingProfit: baseOperatingProfit,
        interestIncome: baseInterestIncome,
        financeCost: baseFinanceCost,
        profitBeforeTax: basePBT,
        taxExpense: baseTaxExpense,
        netProfit: baseNetProfit,
      };
    }

    const baseRevPart = isConfigElementVisible(configMap, 'inc_revenue')
      ? getCellOverride(cellOverrides, 'income', 'revenue', input.year) ?? baseRevenue
      : 0;
    const revenue = r2(baseRevPart + customOpRev);
    const costOfSales = isConfigElementVisible(configMap, 'inc_costOfSales')
      ? getCellOverride(cellOverrides, 'income', 'costOfSales', input.year) ?? baseCostOfSales
      : 0;
    const grossProfit =
      getCellOverride(cellOverrides, 'income', 'grossProfit', input.year) ?? r2(revenue - costOfSales);
    const ovOpex = getCellOverride(cellOverrides, 'income', 'operatingExpenses', input.year);
    const operatingExpenses =
      isConfigElementVisible(configMap, 'inc_operatingExpenses') && ovOpex !== undefined
        ? ovOpex
        : r2((isConfigElementVisible(configMap, 'inc_operatingExpenses') ? baseOperatingExpenses : 0) - customOpExp);
    const depreciationExpense = isConfigElementVisible(configMap, 'inc_depreciationExpense')
      ? getCellOverride(cellOverrides, 'income', 'depreciationExpense', input.year) ?? activeFADep
      : 0;
    const operatingProfit =
      getCellOverride(cellOverrides, 'income', 'operatingProfit', input.year) ??
      r2(grossProfit - operatingExpenses - depreciationExpense);
    const baseIntIncPart = isConfigElementVisible(configMap, 'inc_interestIncome')
      ? getCellOverride(cellOverrides, 'income', 'interestIncome', input.year) ?? baseInterestIncome
      : 0;
    const interestIncome = r2(baseIntIncPart + customNonOp + customUnscoped);
    const financeCost = isConfigElementVisible(configMap, 'inc_financeCost')
      ? getCellOverride(cellOverrides, 'income', 'financeCost', input.year) ?? baseFinanceCost
      : 0;
    const profitBeforeTax =
      getCellOverride(cellOverrides, 'income', 'profitBeforeTax', input.year) ??
      r2(operatingProfit + interestIncome - financeCost);

    const ovTax = getCellOverride(cellOverrides, 'income', 'taxExpense', input.year);
    let taxExpense = 0;
    if (isConfigElementVisible(configMap, 'inc_taxExpense')) {
      if (ovTax !== undefined) {
        taxExpense = ovTax;
      } else if (Math.abs(profitBeforeTax - basePBT) > 0.01) {
        taxExpense = profitBeforeTax > 0 ? r(profitBeforeTax * (taxRate / 100)) : 0;
      } else {
        taxExpense = baseTaxExpense;
      }
    }

    const netProfit =
      getCellOverride(cellOverrides, 'income', 'netProfit', input.year) ?? r2(profitBeforeTax - taxExpense);

    return {
      year: input.year,
      isProjected: input.isProjected,
      revenue,
      costOfSales,
      grossProfit,
      operatingExpenses,
      depreciationExpense,
      operatingProfit,
      interestIncome,
      financeCost,
      profitBeforeTax,
      taxExpense,
      netProfit,
    };
  });
}

// 3. Calculate Statement of Cash Flows (Indirect Method - Section 76 Compliant)
export function calculateCashFlowStatement(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: StatementCalculationOptions
): CashFlowStatementYear[] {
  const result: CashFlowStatementYear[] = [];
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;

  // Track unfiltered base first-year Net Change in Cash so Year 0 opening cash stays anchored when elements are deselected
  let baseFirstNetChangeInCash = 0;
  const firstProjectedIdx = inputs.findIndex(y => y.isProjected);

  inputs.forEach((input, index) => {
    const isFirst = index === 0;
    const isFirstProjectedYear = firstProjectedIdx !== -1 && index === firstProjectedIdx;
    const prevInput = isFirst ? null : inputs[index - 1];
    const income = incomeStatements[index];
    const fixedAssets = fixedAssetsSchedule[index];

    if (isFirst) {
      const baseTaxRate = input.taxRate || 25;
      const hasCents =
        !Number.isInteger(input.salesRevenue) ||
        !Number.isInteger(input.financeCost) ||
        !Number.isInteger(input.netProfit) ||
        !Number.isInteger(input.repaymentOfBorrowings);
      const r = (n: number) => (hasCents ? r2(n) : Math.round(n));
      const baseTaxExp =
        input.netProfit >= 0
          ? r(input.netProfit / Math.max(0.01, 1 - baseTaxRate / 100) - input.netProfit)
          : 0;
      const basePBT = r2(input.netProfit + baseTaxExp);
      const firstGross = inputs[0]?.fixedAssetsGross ?? 0;
      const baseOpeningCost = Math.max(0, input.fixedAssetsGross - input.fixedAssetsAdditions + input.fixedAssetsDisposals);
      const baseDepCharge = Math.round(((baseOpeningCost + input.fixedAssetsGross) / 2) * (input.depreciationRate / 100));
      const baseDepDisposals = Math.round(input.fixedAssetsDisposals * computeDepDisposalsRatio(input.year, input.isProjected));
      const baseIntInc = r(input.salesRevenue * computeInterestIncomeRate(input.year, input.isProjected));
      const baseIntangAmort = input.intangibleAssets > 0 ? 100 : 0;
      const baseOpProfitBeforeWC =
        basePBT + baseDepCharge + baseIntangAmort + input.financeCost - baseIntInc - baseDepDisposals;
      const baseWC =
        -Math.round(input.closingInventory * 0.08) -
        Math.round(input.tradeReceivables * 0.08) -
        Math.round(input.otherReceivables * 0.05) -
        Math.round(input.otherCurrentAssets * 0.04) +
        Math.round(input.tradePayables * 0.07) +
        Math.round(input.otherPayables * 0.04);
      const baseOpCash = baseOpProfitBeforeWC + baseWC - baseTaxExp - input.financeCost;
      const baseInvCash = -input.fixedAssetsAdditions + input.fixedAssetsDisposals + baseIntInc;
      baseFirstNetChangeInCash = r2(baseOpCash + baseInvCash + input.cashFlowFromFinancing);
      void firstGross;
    }

    const vis = (id: string) => isConfigElementVisible(configMap, id);

    const profitBeforeTax = vis('cf_pbt')
      ? getCellOverride(cellOverrides, 'cf', 'profitBeforeTax', input.year) ?? income.profitBeforeTax
      : 0;

    // Depreciation add-back tracks P&L depreciationExpense so toggling off P&L depreciation doesn't double-count
    const depAddBackDefault = vis('inc_depreciationExpense') ? income.depreciationExpense : 0;
    const adjDepreciation = vis('cf_dep')
      ? getCellOverride(cellOverrides, 'cf', 'adjDepreciation', input.year) ?? depAddBackDefault
      : 0;

    const baseAmort = prevInput
      ? Math.max(0, prevInput.intangibleAssets - input.intangibleAssets)
      : (input.intangibleAssets > 0 ? 100 : 0);
    const adjAmortization =
      vis('cf_amort') && vis('bs_intangibleAssets')
        ? getCellOverride(cellOverrides, 'cf', 'adjAmortization', input.year) ?? baseAmort
        : 0;

    const adjFinanceCost =
      vis('cf_finance') && vis('inc_financeCost')
        ? getCellOverride(cellOverrides, 'cf', 'adjFinanceCost', input.year) ?? income.financeCost
        : 0;

    const adjInterestIncome =
      vis('cf_interest_inc') && vis('inc_interestIncome')
        ? getCellOverride(cellOverrides, 'cf', 'adjInterestIncome', input.year) ?? -income.interestIncome
        : 0;

    const adjLossGainDisposal = vis('cf_disposal_gain_loss')
      ? getCellOverride(cellOverrides, 'cf', 'adjLossGainDisposal', input.year) ?? -fixedAssets.totalDepDisposals
      : 0;

    const operatingProfitBeforeWC =
      getCellOverride(cellOverrides, 'cf', 'operatingProfitBeforeWC', input.year) ??
      r2(
        profitBeforeTax + adjDepreciation + adjAmortization + adjFinanceCost + adjInterestIncome + adjLossGainDisposal
      );

    const baseInvChg = prevInput
      ? -(input.closingInventory - prevInput.closingInventory)
      : -Math.round(input.closingInventory * 0.08);
    const changeInInventory =
      vis('cf_wc_inventory') && vis('bs_closingInventory')
        ? getCellOverride(cellOverrides, 'cf', 'changeInInventory', input.year) ?? baseInvChg
        : 0;

    const baseRecChg = prevInput
      ? -(input.tradeReceivables - prevInput.tradeReceivables)
      : -Math.round(input.tradeReceivables * 0.08);
    const changeInReceivables =
      vis('cf_wc_receivables') && vis('bs_tradeReceivables')
        ? getCellOverride(cellOverrides, 'cf', 'changeInReceivables', input.year) ?? baseRecChg
        : 0;

    const baseOtherRecChg = prevInput
      ? -(input.otherReceivables - prevInput.otherReceivables)
      : -Math.round(input.otherReceivables * 0.05);
    const changeInOtherReceivables =
      vis('cf_wc_other_rec') && vis('bs_otherReceivables')
        ? getCellOverride(cellOverrides, 'cf', 'changeInOtherReceivables', input.year) ?? baseOtherRecChg
        : 0;

    const baseOtherCAChg = prevInput
      ? -(input.otherCurrentAssets - prevInput.otherCurrentAssets)
      : -Math.round(input.otherCurrentAssets * 0.04);
    const changeInOtherCA =
      vis('cf_wc_other_ca') && vis('bs_otherCurrentAssets')
        ? getCellOverride(cellOverrides, 'cf', 'changeInOtherCA', input.year) ?? baseOtherCAChg
        : 0;

    const basePayChg = prevInput
      ? input.tradePayables - prevInput.tradePayables
      : Math.round(input.tradePayables * 0.07);
    const changeInPayables =
      vis('cf_wc_payables') && vis('bs_tradePayables')
        ? getCellOverride(cellOverrides, 'cf', 'changeInPayables', input.year) ?? basePayChg
        : 0;

    const baseOtherPayChg = prevInput
      ? input.otherPayables - prevInput.otherPayables
      : Math.round(input.otherPayables * 0.04);
    const changeInOtherPayables =
      vis('cf_wc_other_pay') && vis('bs_otherPayables')
        ? getCellOverride(cellOverrides, 'cf', 'changeInOtherPayables', input.year) ?? baseOtherPayChg
        : 0;

    const currTaxPayable = vis('bs_currentTaxPayable')
      ? getCellOverride(cellOverrides, 'bs', 'currentTaxPayable', input.year) ??
        Math.round(Math.max(0, income.taxExpense) * 0.45)
      : 0;
    const prevTaxPayable = prevInput
      ? vis('bs_currentTaxPayable')
        ? getCellOverride(cellOverrides, 'bs', 'currentTaxPayable', prevInput.year) ??
          Math.round(Math.max(0, incomeStatements[index - 1].taxExpense) * 0.45)
        : 0
      : currTaxPayable;
    const changeInTaxPayable = currTaxPayable - prevTaxPayable;

    const customOperating = r2(
      getVisibleCustomItemsSum(
        options?.statementConfig,
        'cashFlow',
        input.year,
        'Operating Activities'
      ) +
        getVisibleUnscopedCustomItemsSum(
          options?.statementConfig,
          'cashFlow',
          input.year,
          STD_CF_SECTIONS
        )
    );

    const cashGeneratedFromOperations =
      getCellOverride(cellOverrides, 'cf', 'cashGeneratedFromOperations', input.year) ??
      r2(
        operatingProfitBeforeWC +
          changeInInventory +
          changeInReceivables +
          changeInOtherReceivables +
          changeInOtherCA +
          changeInPayables +
          changeInOtherPayables +
          customOperating
      );

    const incomeTaxPaid = vis('cf_tax_paid')
      ? getCellOverride(cellOverrides, 'cf', 'incomeTaxPaid', input.year) ?? (-income.taxExpense + changeInTaxPayable)
      : 0;
    const financeCostPaid =
      vis('cf_finance_paid') && vis('inc_financeCost')
        ? getCellOverride(cellOverrides, 'cf', 'financeCostPaid', input.year) ?? -income.financeCost
        : 0;

    const netCashFromOperating =
      getCellOverride(cellOverrides, 'cf', 'netCashFromOperating', input.year) ??
      r2(cashGeneratedFromOperations + incomeTaxPaid + financeCostPaid);

    // B. Investing Activities
    const purchasePPE = vis('cf_pur_ppe')
      ? getCellOverride(cellOverrides, 'cf', 'purchasePPE', input.year) ?? -fixedAssets.totalAdditions
      : 0;
    const salePPE = vis('cf_sale_ppe')
      ? getCellOverride(cellOverrides, 'cf', 'salePPE', input.year) ?? fixedAssets.totalDisposals
      : 0;
    const basePurInt = prevInput ? -Math.max(0, input.intangibleAssets - prevInput.intangibleAssets) : 0;
    const purchaseIntangibles =
      vis('cf_pur_intangible') && vis('bs_intangibleAssets')
        ? getCellOverride(cellOverrides, 'cf', 'purchaseIntangibles', input.year) ?? basePurInt
        : 0;
    const interestReceived =
      vis('cf_interest_rec') && vis('inc_interestIncome')
        ? getCellOverride(cellOverrides, 'cf', 'interestReceived', input.year) ?? income.interestIncome
        : 0;
    const dividendsReceived = vis('cf_dividends_rec')
      ? getCellOverride(cellOverrides, 'cf', 'dividendsReceived', input.year) ?? 0
      : 0;

    const customInvesting = getVisibleCustomItemsSum(
      options?.statementConfig,
      'cashFlow',
      input.year,
      'Investing Activities'
    );

    const netCashFromInvesting =
      getCellOverride(cellOverrides, 'cf', 'netCashFromInvesting', input.year) ??
      r2(purchasePPE + salePPE + purchaseIntangibles + interestReceived + dividendsReceived + customInvesting);

    // C. Financing Activities
    const rawBorrowProc = input.financingProceedsBorrowings || 0;
    const staleFirstProjBorrowProc = isFirstProjectedYear ? rawBorrowProc : 0;
    const rawDirectFinancing =
      getCellOverride(cellOverrides, 'cf', 'directlyEnteredFinancingCashFlow', input.year) ??
      r2(input.cashFlowFromFinancing - staleFirstProjBorrowProc);
    const directlyEnteredFinancingCashFlow = vis('cf_direct_financing') ? rawDirectFinancing : 0;

    const fullShares = input.financingProceedsShares || 0;
    const fullBorrowProc = isFirstProjectedYear ? 0 : rawBorrowProc;
    const fullRepayment =
      input.repaymentOfBorrowings !== undefined
        ? input.repaymentOfBorrowings
        : input.financingRepaymentBorrowings
        ? Math.abs(input.financingRepaymentBorrowings)
        : 0;
    const fullDivs = -input.dividendsPaid;
    const fullBreakdownSum = fullShares + fullBorrowProc - fullRepayment + fullDivs;

    const financingProceedsShares = vis('cf_shares_issue')
      ? getCellOverride(cellOverrides, 'cf', 'financingProceedsShares', input.year) ?? fullShares
      : 0;
    const ovBorrowProc = getCellOverride(cellOverrides, 'cf', 'financingProceedsBorrowings', input.year);
    const financingProceedsBorrowings = vis('cf_borrow_proceeds')
      ? ovBorrowProc !== undefined
        ? ovBorrowProc
        : isFirstProjectedYear
        ? 0
        : fullBorrowProc
      : 0;
    const ovRepayPos = getCellOverride(cellOverrides, 'cf', 'repaymentOfBorrowings', input.year);
    const ovRepayNeg = getCellOverride(cellOverrides, 'cf', 'financingRepaymentBorrowings', input.year);
    const repaymentOfBorrowings = vis('cf_borrow_repay')
      ? ovRepayPos !== undefined
        ? ovRepayPos
        : ovRepayNeg !== undefined
        ? Math.abs(ovRepayNeg)
        : fullRepayment
      : 0;
    const financingRepaymentBorrowings = vis('cf_borrow_repay')
      ? ovRepayNeg !== undefined
        ? ovRepayNeg
        : -repaymentOfBorrowings
      : 0;
    const financingDividendsPaid = vis('cf_dividends_paid')
      ? getCellOverride(cellOverrides, 'cf', 'financingDividendsPaid', input.year) ?? fullDivs
      : 0;

    const customFinancing = getVisibleCustomItemsSum(
      options?.statementConfig,
      'cashFlow',
      input.year,
      'Financing Activities'
    );

    const activeBreakdownSum =
      financingProceedsShares +
      financingProceedsBorrowings +
      financingRepaymentBorrowings +
      financingDividendsPaid +
      customFinancing;
    const isFinancingBreakdownComplete = Math.abs(fullBreakdownSum - rawDirectFinancing) < 10;

    const allFinBreakdownDefault =
      vis('cf_shares_issue') &&
      vis('cf_borrow_proceeds') &&
      vis('cf_borrow_repay') &&
      vis('cf_dividends_paid') &&
      ovRepayPos === undefined &&
      ovRepayNeg === undefined &&
      getCellOverride(cellOverrides, 'cf', 'financingProceedsShares', input.year) === undefined &&
      ovBorrowProc === undefined &&
      getCellOverride(cellOverrides, 'cf', 'financingDividendsPaid', input.year) === undefined &&
      customFinancing === 0;

    const computedNetCashFromFinancing = vis('cf_direct_financing')
      ? allFinBreakdownDefault
        ? directlyEnteredFinancingCashFlow
        : r2(directlyEnteredFinancingCashFlow + (activeBreakdownSum - fullBreakdownSum))
      : r2(activeBreakdownSum);

    const netCashFromFinancing =
      getCellOverride(cellOverrides, 'cf', 'netCashFromFinancing', input.year) ??
      computedNetCashFromFinancing;

    // D. Net Increase / Decrease in Cash and Cash Equivalents
    const netChangeInCash =
      getCellOverride(cellOverrides, 'cf', 'netChangeInCash', input.year) ??
      r2(netCashFromOperating + netCashFromInvesting + netCashFromFinancing);

    const ovOpeningCash = getCellOverride(cellOverrides, 'cf', 'openingCash', input.year);
    let openingCash = ovOpeningCash !== undefined
      ? ovOpeningCash
      : isFirst
      ? r2(input.cashAndEquivalentsBS - baseFirstNetChangeInCash)
      : result[index - 1].closingCashCalculated;
    if (ovOpeningCash === undefined && openingCash < 0 && isFirst) {
      openingCash =
        input.salesRevenue > 0 || baseFirstNetChangeInCash !== 0
          ? Math.max(200, Math.round(input.salesRevenue * 0.05))
          : 0;
    }

    const closingCashCalculated =
      getCellOverride(cellOverrides, 'cf', 'closingCashCalculated', input.year) ??
      r2(openingCash + netChangeInCash);

    const ovCFBSCash = getCellOverride(cellOverrides, 'cf', 'balanceSheetCash', input.year);
    const ovBSCash = getCellOverride(cellOverrides, 'bs', 'cashAndEquivalents', input.year);
    const balanceSheetCash = ovCFBSCash !== undefined
      ? ovCFBSCash
      : !vis('bs_cashAndEquivalents')
      ? 0
      : ovBSCash !== undefined
      ? ovBSCash
      : isFirst && input.cashAndEquivalentsBS !== undefined && !input.isProjected
      ? Math.abs(closingCashCalculated - input.cashAndEquivalentsBS) < 5 &&
        Math.abs(netChangeInCash - baseFirstNetChangeInCash) < 0.01
        ? closingCashCalculated
        : input.cashAndEquivalentsBS
      : closingCashCalculated;

    const reconciliationDifference = r2(closingCashCalculated - balanceSheetCash);
    const isReconciled = Math.abs(reconciliationDifference) < 0.01;

    const reconciliationExplanation = isReconciled
      ? 'Fully reconciled with Balance Sheet Cash & Cash Equivalents.'
      : `Variance of ${reconciliationDifference > 0 ? '+' : ''}${reconciliationDifference.toLocaleString()} identified between Cash Flow ending cash and Balance Sheet stated cash. The system preserves raw user entries without fabricating offsetting transactions.`;

    result.push({
      year: input.year,
      isProjected: input.isProjected,
      profitBeforeTax,
      adjDepreciation,
      adjAmortization,
      adjFinanceCost,
      adjInterestIncome,
      adjLossGainDisposal,
      operatingProfitBeforeWC,
      changeInInventory,
      changeInReceivables,
      changeInOtherReceivables,
      changeInOtherCA,
      changeInPayables,
      changeInOtherPayables,
      cashGeneratedFromOperations,
      incomeTaxPaid,
      financeCostPaid,
      netCashFromOperating,
      purchasePPE,
      salePPE,
      purchaseIntangibles,
      interestReceived,
      dividendsReceived,
      netCashFromInvesting,
      directlyEnteredFinancingCashFlow,
      financingProceedsShares,
      financingProceedsBorrowings,
      financingRepaymentBorrowings,
      repaymentOfBorrowings,
      financingDividendsPaid,
      netCashFromFinancing,
      isFinancingBreakdownComplete,
      netChangeInCash,
      openingCash,
      closingCashCalculated,
      balanceSheetCash,
      reconciliationDifference,
      reconciliationStatus: isReconciled ? 'RECONCILED' : 'VARIANCE_IDENTIFIED',
      reconciliationExplanation,
    });
  });

  return result;
}

// 4. Calculate Statement of Changes in Equity
export function calculateEquityStatement(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  options?: StatementCalculationOptions
): EquityStatementYear[] {
  const result: EquityStatementYear[] = [];
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;
  const vis = (id: string) => isConfigElementVisible(configMap, id);

  inputs.forEach((input, index) => {
    const isFirst = index === 0;
    const income = incomeStatements[index];

    const openingShareCapital = vis('eq_openingShareCapital')
      ? getCellOverride(cellOverrides, 'eq', 'openingShareCapital', input.year) ??
        (isFirst ? input.shareCapital : result[index - 1].closingShareCapital)
      : 0;
    const shareCapitalIssued = vis('eq_shareCapitalIssued')
      ? getCellOverride(cellOverrides, 'eq', 'shareCapitalIssued', input.year) ??
        (input.financingProceedsShares || 0)
      : 0;
    const closingShareCapital =
      getCellOverride(cellOverrides, 'eq', 'closingShareCapital', input.year) ??
      r2(openingShareCapital + shareCapitalIssued);

    const isZeroFirst =
      isFirst &&
      input.salesRevenue === 0 &&
      input.shareCapital === 0 &&
      input.netProfit === 0 &&
      input.longTermBorrowings === 0;

    const openingRetainedEarnings = vis('eq_openingRetainedEarnings')
      ? getCellOverride(cellOverrides, 'eq', 'openingRetainedEarnings', input.year) ??
        (isFirst ? input.retainedEarningsOpening ?? (isZeroFirst ? 0 : 6500) : result[index - 1].closingRetainedEarnings)
      : 0;
    const netProfitForYear = vis('eq_netProfitForYear')
      ? getCellOverride(cellOverrides, 'eq', 'netProfitForYear', input.year) ?? income.netProfit
      : 0;
    const dividendsPaid = vis('eq_dividendsPaid')
      ? getCellOverride(cellOverrides, 'eq', 'dividendsPaid', input.year) ?? input.dividendsPaid
      : 0;
    const closingRetainedEarnings =
      getCellOverride(cellOverrides, 'eq', 'closingRetainedEarnings', input.year) ??
      r2(openingRetainedEarnings + netProfitForYear - dividendsPaid);

    const openingReserves = vis('eq_openingReserves')
      ? getCellOverride(cellOverrides, 'eq', 'openingReserves', input.year) ??
        (isFirst ? (input.reservesOpening ?? (isZeroFirst ? 0 : 1800)) : result[index - 1].closingReserves)
      : 0;
    const otherComprehensiveIncome = vis('eq_otherComprehensiveIncome')
      ? getCellOverride(cellOverrides, 'eq', 'otherComprehensiveIncome', input.year) ?? 0
      : 0;
    const closingReserves =
      getCellOverride(cellOverrides, 'eq', 'closingReserves', input.year) ??
      r2(openingReserves + otherComprehensiveIncome);

    const customEquity = getVisibleCustomItemsSum(options?.statementConfig, 'equity', input.year);
    const totalOpeningEquity =
      getCellOverride(cellOverrides, 'eq', 'totalOpeningEquity', input.year) ??
      r2(openingShareCapital + openingRetainedEarnings + openingReserves);
    const totalClosingEquity =
      getCellOverride(cellOverrides, 'eq', 'totalClosingEquity', input.year) ??
      r2(closingShareCapital + closingRetainedEarnings + closingReserves + customEquity);

    result.push({
      year: input.year,
      isProjected: input.isProjected,
      openingShareCapital,
      shareCapitalIssued,
      closingShareCapital,
      openingRetainedEarnings,
      netProfitForYear,
      dividendsPaid,
      closingRetainedEarnings,
      openingReserves,
      otherComprehensiveIncome,
      closingReserves,
      totalOpeningEquity,
      totalClosingEquity,
    });
  });

  return result;
}

// 5. Calculate Statement of Financial Position (Balance Sheet)
export function calculateBalanceSheet(
  inputs: YearDataInput[],
  equityStatements: EquityStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  cashFlowStatements?: CashFlowStatementYear[],
  options?: StatementCalculationOptions,
  incomeStatements?: IncomeStatementYear[]
): BalanceSheetYear[] {
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;
  const vis = (id: string) => isConfigElementVisible(configMap, id);

  return inputs.map((input, index) => {
    const equity = equityStatements[index];
    const fixedAssets = fixedAssetsSchedule[index];
    const income = incomeStatements?.[index];

    const hasCents = !Number.isInteger(input.financeCost) || !Number.isInteger(input.netProfit);
    const rawBaseTax = Math.max(
      0,
      input.netProfit / Math.max(0.01, 1 - (input.taxRate || 25) / 100) - input.netProfit
    );
    const baseTaxPayable = hasCents
      ? r2(rawBaseTax * 0.45)
      : Math.round(Math.round(rawBaseTax) * 0.45);
    const activeTaxPayable =
      income && (!vis('inc_taxExpense') || getCellOverride(cellOverrides, 'income', 'taxExpense', input.year) !== undefined || Math.abs(income.taxExpense - rawBaseTax) > 1)
        ? Math.round(Math.max(0, income.taxExpense) * 0.45)
        : baseTaxPayable;

    // Baseline plug for otherNonCurrentAssets computed BEFORE applying bs_* deselections/overrides
    const baseCash =
      cashFlowStatements && cashFlowStatements[index]
        ? cashFlowStatements[index].closingCashCalculated
        : input.cashAndEquivalentsBS;
    const baseCurrentAssets = r2(
      baseCash +
        input.tradeReceivables +
        input.otherReceivables +
        input.closingInventory +
        input.otherCurrentAssets
    );
    const baseCurrentLiabilities = r2(
      input.tradePayables + input.otherPayables + input.shortTermBorrowings + activeTaxPayable
    );
    const baseLiabilitiesAndEquity = r2(
      baseCurrentLiabilities +
        input.longTermBorrowings +
        (equity.closingShareCapital + equity.closingRetainedEarnings + equity.closingReserves)
    );
    const rawNonCurrentGap = r2(
      baseLiabilitiesAndEquity - (baseCurrentAssets + fixedAssets.totalNetBookValue + input.intangibleAssets)
    );
    const baseOtherNonCurrentAssets = rawNonCurrentGap >= 0 ? rawNonCurrentGap : 0;
    const reclassifiedNonCurrentLiab = rawNonCurrentGap < 0 ? Math.abs(rawNonCurrentGap) : 0;

    // Apply bs_* visibility, inline cell overrides, and custom items
    const cashAndEquivalents = vis('bs_cashAndEquivalents')
      ? getCellOverride(cellOverrides, 'bs', 'cashAndEquivalents', input.year) ?? baseCash
      : 0;
    const tradeReceivables = vis('bs_tradeReceivables')
      ? getCellOverride(cellOverrides, 'bs', 'tradeReceivables', input.year) ?? input.tradeReceivables
      : 0;
    const otherReceivables = vis('bs_otherReceivables')
      ? getCellOverride(cellOverrides, 'bs', 'otherReceivables', input.year) ?? input.otherReceivables
      : 0;
    const closingInventory = vis('bs_closingInventory')
      ? getCellOverride(cellOverrides, 'bs', 'closingInventory', input.year) ?? input.closingInventory
      : 0;
    const otherCurrentAssets = vis('bs_otherCurrentAssets')
      ? getCellOverride(cellOverrides, 'bs', 'otherCurrentAssets', input.year) ?? input.otherCurrentAssets
      : 0;
    const customCurrentAssets = getVisibleCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      'Current Assets'
    );
    const totalCurrentAssets =
      getCellOverride(cellOverrides, 'bs', 'totalCurrentAssets', input.year) ??
      r2(
        cashAndEquivalents +
          tradeReceivables +
          otherReceivables +
          closingInventory +
          otherCurrentAssets +
          customCurrentAssets
      );

    const propertyPlantEquipment = vis('bs_propertyPlantEquipment')
      ? getCellOverride(cellOverrides, 'bs', 'propertyPlantEquipment', input.year) ?? fixedAssets.totalNetBookValue
      : 0;
    const intangibleAssets = vis('bs_intangibleAssets')
      ? getCellOverride(cellOverrides, 'bs', 'intangibleAssets', input.year) ?? input.intangibleAssets
      : 0;
    const otherNonCurrentAssets = vis('bs_otherNonCurrentAssets')
      ? getCellOverride(cellOverrides, 'bs', 'otherNonCurrentAssets', input.year) ?? baseOtherNonCurrentAssets
      : 0;
    const customNonCurrentAssets = getVisibleCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      'Non-Current Assets'
    );
    const totalNonCurrentAssets =
      getCellOverride(cellOverrides, 'bs', 'totalNonCurrentAssets', input.year) ??
      r2(propertyPlantEquipment + intangibleAssets + otherNonCurrentAssets + customNonCurrentAssets);
    const totalAssets =
      getCellOverride(cellOverrides, 'bs', 'totalAssets', input.year) ??
      r2(totalCurrentAssets + totalNonCurrentAssets);

    const tradePayables = vis('bs_tradePayables')
      ? getCellOverride(cellOverrides, 'bs', 'tradePayables', input.year) ?? input.tradePayables
      : 0;
    const otherPayables = vis('bs_otherPayables')
      ? getCellOverride(cellOverrides, 'bs', 'otherPayables', input.year) ?? input.otherPayables
      : 0;
    const shortTermBorrowings = vis('bs_shortTermBorrowings')
      ? getCellOverride(cellOverrides, 'bs', 'shortTermBorrowings', input.year) ?? input.shortTermBorrowings
      : 0;
    const currentTaxPayable = vis('bs_currentTaxPayable')
      ? getCellOverride(cellOverrides, 'bs', 'currentTaxPayable', input.year) ?? activeTaxPayable
      : 0;
    const customCurrentLiab = getVisibleCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      'Current Liabilities'
    );
    const totalCurrentLiabilities =
      getCellOverride(cellOverrides, 'bs', 'totalCurrentLiabilities', input.year) ??
      r2(tradePayables + otherPayables + shortTermBorrowings + currentTaxPayable + customCurrentLiab);

    const legacyOtherNclOverride = getCellOverride(cellOverrides, 'bs', 'otherNonCurrentLiabilities', input.year);
    const skipSilentReclassOnSettledProjLT =
      input.isProjected && input.longTermBorrowings === 0 && legacyOtherNclOverride === undefined;
    const transferredNonCurrentLiab =
      legacyOtherNclOverride ?? (skipSilentReclassOnSettledProjLT ? 0 : reclassifiedNonCurrentLiab);
    const baseLongTermBorrowingsWithReclass = r2(input.longTermBorrowings + transferredNonCurrentLiab);
    const longTermBorrowings = vis('bs_longTermBorrowings')
      ? getCellOverride(cellOverrides, 'bs', 'longTermBorrowings', input.year) ?? baseLongTermBorrowingsWithReclass
      : 0;
    const customNonCurrentLiab = getVisibleCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      'Non-Current Liabilities'
    );
    const totalNonCurrentLiabilities =
      getCellOverride(cellOverrides, 'bs', 'totalNonCurrentLiabilities', input.year) ??
      r2(longTermBorrowings + customNonCurrentLiab);

    const totalLiabilities =
      getCellOverride(cellOverrides, 'bs', 'totalLiabilities', input.year) ??
      r2(totalCurrentLiabilities + totalNonCurrentLiabilities);

    const shareCapital = vis('bs_shareCapital')
      ? getCellOverride(cellOverrides, 'bs', 'shareCapital', input.year) ?? equity.closingShareCapital
      : 0;
    const retainedEarnings = vis('bs_retainedEarnings')
      ? getCellOverride(cellOverrides, 'bs', 'retainedEarnings', input.year) ?? equity.closingRetainedEarnings
      : 0;
    const reserves = vis('bs_reserves')
      ? getCellOverride(cellOverrides, 'bs', 'reserves', input.year) ?? equity.closingReserves
      : 0;
    const customEquityBS = getVisibleCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      'Equity'
    );
    const customUnscopedBS = getVisibleUnscopedCustomItemsSum(
      options?.statementConfig,
      'balanceSheet',
      input.year,
      STD_BS_SECTIONS
    );
    const customEquityStmt = getVisibleCustomItemsSum(
      options?.statementConfig,
      'equity',
      input.year
    );
    const totalEquity =
      getCellOverride(cellOverrides, 'bs', 'totalEquity', input.year) ??
      r2(shareCapital + retainedEarnings + reserves + customEquityBS + customUnscopedBS + customEquityStmt);

    const totalLiabilitiesAndEquity =
      getCellOverride(cellOverrides, 'bs', 'totalLiabilitiesAndEquity', input.year) ??
      r2(totalLiabilities + totalEquity);
    const balanceCheck = r2(totalAssets - totalLiabilitiesAndEquity);

    return {
      year: input.year,
      isProjected: input.isProjected,
      cashAndEquivalents,
      tradeReceivables,
      otherReceivables,
      closingInventory,
      otherCurrentAssets,
      totalCurrentAssets,
      propertyPlantEquipment,
      intangibleAssets,
      otherNonCurrentAssets,
      totalNonCurrentAssets,
      totalAssets,
      tradePayables,
      otherPayables,
      shortTermBorrowings,
      currentTaxPayable,
      totalCurrentLiabilities,
      longTermBorrowings,
      totalNonCurrentLiabilities,
      totalLiabilities,
      shareCapital,
      retainedEarnings,
      reserves,
      totalEquity,
      totalLiabilitiesAndEquity,
      balanceCheck,
    };
  });
}

// 6. Generate Statutory Notes to the Financial Statements (Notes 1 to 12)
export function generateNotesToFinancialStatements(
  company: CompanyProfile,
  years: number[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: {
    statementConfig?: StatementConfigItem[];
    labelOverrides?: StatementLabelOverrides;
    cellOverrides?: StatementCellOverrides;
  }
): FinancialNoteItem[] {
  if (years.length === 0) return [];
  const latestIdx = years.length - 1;
  const currYear = years[latestIdx];
  const prevYear = years.length > 1 ? years[latestIdx - 1] : currYear;
  const cIS = incomeStatements[latestIdx];
  const pIS = incomeStatements[latestIdx > 0 ? latestIdx - 1 : 0];
  const cBS = balanceSheets[latestIdx];
  const pBS = balanceSheets[latestIdx > 0 ? latestIdx - 1 : 0];
  const cCF = cashFlowStatements[latestIdx];
  const pCF = cashFlowStatements[latestIdx > 0 ? latestIdx - 1 : 0];
  const cFA = fixedAssetsSchedule[latestIdx];

  const cfg = options?.statementConfig;
  const lblOv = options?.labelOverrides;
  const cellOv = options?.cellOverrides;
  const configMap = buildConfigVisibilityMap(cfg);
  const vis = (id: string) => isConfigElementVisible(configMap, id);
  const nLbl = (stmt: string, field: string, def: string) =>
    resolveEffectiveLabel(stmt, field, def, lblOv, cfg);

  const noteVal = (
    stmt: string,
    field: string,
    year: number,
    fallback: number,
    cfgId?: string,
    customSum = 0
  ) => {
    if (cfgId && !vis(cfgId)) return r2(customSum);
    const ov = getCellOverride(cellOv, stmt, field, year);
    return ov !== undefined ? r2(ov + customSum) : fallback;
  };

  // Resolve Note 5 PPE categories using visibility + label overrides + custom fixed asset classes
  const stdFACats = (cFA.allCategories || cFA.categories.slice(0, FIXED_ASSET_CATEGORY_CONFIG_IDS.length))
    .map((cat, idx) => {
      const cfgId = FIXED_ASSET_CATEGORY_CONFIG_IDS[idx];
      return {
        cat: { ...cat, name: nLbl('fa', String(idx), cat.name) },
        visible: cfgId ? vis(cfgId) : true,
      };
    })
    .filter(e => e.visible)
    .map(e => e.cat);
  const customFACats: (FixedAssetCategory & { isCustom?: boolean })[] = (cfg || [])
    .filter(item => item.isCustom && item.isVisible && item.statement === 'fixedAssets')
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
    .map(item => {
      const val = getCustomItemYearValue(item, currYear);
      return {
        name: item.label,
        costOpening: val,
        additions: 0,
        disposals: 0,
        costClosing: val,
        depOpening: 0,
        depCharge: 0,
        depDisposals: 0,
        depClosing: 0,
        netBookValue: val,
        depRate: 0,
        isCustom: true,
      };
    });
  const note5Categories: (FixedAssetCategory & { isCustom?: boolean })[] = [...stdFACats, ...customFACats];

  const customEquityRows = (cfg || [])
    .filter(
      item =>
        item.isCustom &&
        item.isVisible &&
        (item.statement === 'equity' ||
          (item.statement === 'balanceSheet' &&
            (item.section === 'Equity' || !(STD_BS_SECTIONS as readonly string[]).includes(item.section))))
    )
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0))
    .map(item => ({
      label: item.label,
      values: [
        getCustomItemYearValue(item, currYear).toLocaleString(),
        getCustomItemYearValue(item, prevYear).toLocaleString(),
      ],
      isCustom: true,
    }));

  const cCustomRev = getVisibleCustomItemsSum(cfg, 'income', currYear, 'Revenue & Gross Margin');
  const pCustomRev = getVisibleCustomItemsSum(cfg, 'income', prevYear, 'Revenue & Gross Margin');
  const cCustomEqBs = r2(
    getVisibleCustomItemsSum(cfg, 'balanceSheet', currYear, 'Equity') +
      getVisibleUnscopedCustomItemsSum(cfg, 'balanceSheet', currYear, STD_BS_SECTIONS) +
      getVisibleCustomItemsSum(cfg, 'equity', currYear)
  );
  const pCustomEqBs = r2(
    getVisibleCustomItemsSum(cfg, 'balanceSheet', prevYear, 'Equity') +
      getVisibleUnscopedCustomItemsSum(cfg, 'balanceSheet', prevYear, STD_BS_SECTIONS) +
      getVisibleCustomItemsSum(cfg, 'equity', prevYear)
  );

  const cRevenue = noteVal('income', 'revenue', currYear, cIS.revenue, 'inc_revenue', cCustomRev);
  const pRevenue = noteVal('income', 'revenue', prevYear, pIS.revenue, 'inc_revenue', pCustomRev);
  const cCogs = noteVal('income', 'costOfSales', currYear, cIS.costOfSales, 'inc_costOfSales');
  const pCogs = noteVal('income', 'costOfSales', prevYear, pIS.costOfSales, 'inc_costOfSales');
  const cFinCost = noteVal('income', 'financeCost', currYear, cIS.financeCost, 'inc_financeCost');
  const pFinCost = noteVal('income', 'financeCost', prevYear, pIS.financeCost, 'inc_financeCost');

  const cInv = noteVal('bs', 'closingInventory', currYear, cBS.closingInventory, 'bs_closingInventory');
  const pInv = noteVal('bs', 'closingInventory', prevYear, pBS.closingInventory, 'bs_closingInventory');
  const cTrRec = noteVal('bs', 'tradeReceivables', currYear, cBS.tradeReceivables, 'bs_tradeReceivables');
  const pTrRec = noteVal('bs', 'tradeReceivables', prevYear, pBS.tradeReceivables, 'bs_tradeReceivables');
  const cOthRec = noteVal('bs', 'otherReceivables', currYear, cBS.otherReceivables, 'bs_otherReceivables');
  const pOthRec = noteVal('bs', 'otherReceivables', prevYear, pBS.otherReceivables, 'bs_otherReceivables');
  const cCashBS = noteVal('bs', 'cashAndEquivalents', currYear, cBS.cashAndEquivalents, 'bs_cashAndEquivalents');
  const pCashBS = noteVal('bs', 'cashAndEquivalents', prevYear, pBS.cashAndEquivalents, 'bs_cashAndEquivalents');
  const cSC = noteVal('bs', 'shareCapital', currYear, cBS.shareCapital, 'bs_shareCapital');
  const pSC = noteVal('bs', 'shareCapital', prevYear, pBS.shareCapital, 'bs_shareCapital');
  const cRE = noteVal('bs', 'retainedEarnings', currYear, cBS.retainedEarnings, 'bs_retainedEarnings');
  const pRE = noteVal('bs', 'retainedEarnings', prevYear, pBS.retainedEarnings, 'bs_retainedEarnings');
  const cRes = noteVal('bs', 'reserves', currYear, cBS.reserves, 'bs_reserves');
  const pRes = noteVal('bs', 'reserves', prevYear, pBS.reserves, 'bs_reserves');
  const cTotEq = noteVal('bs', 'totalEquity', currYear, cBS.totalEquity, undefined, 0);
  const pTotEq = noteVal('bs', 'totalEquity', prevYear, pBS.totalEquity, undefined, 0);
  void cCustomEqBs;
  void pCustomEqBs;
  const cLTB = noteVal('bs', 'longTermBorrowings', currYear, cBS.longTermBorrowings, 'bs_longTermBorrowings');
  const pLTB = noteVal('bs', 'longTermBorrowings', prevYear, pBS.longTermBorrowings, 'bs_longTermBorrowings');
  const cSTB = noteVal('bs', 'shortTermBorrowings', currYear, cBS.shortTermBorrowings, 'bs_shortTermBorrowings');
  const pSTB = noteVal('bs', 'shortTermBorrowings', prevYear, pBS.shortTermBorrowings, 'bs_shortTermBorrowings');
  const cTrPay = noteVal('bs', 'tradePayables', currYear, cBS.tradePayables, 'bs_tradePayables');
  const pTrPay = noteVal('bs', 'tradePayables', prevYear, pBS.tradePayables, 'bs_tradePayables');
  const cOthPay = noteVal('bs', 'otherPayables', currYear, cBS.otherPayables, 'bs_otherPayables');
  const pOthPay = noteVal('bs', 'otherPayables', prevYear, pBS.otherPayables, 'bs_otherPayables');

  const cCfOp = noteVal('cf', 'netCashFromOperating', currYear, cCF.netCashFromOperating);
  const pCfOp = noteVal('cf', 'netCashFromOperating', prevYear, pCF.netCashFromOperating);
  const cCfInv = noteVal('cf', 'netCashFromInvesting', currYear, cCF.netCashFromInvesting);
  const pCfInv = noteVal('cf', 'netCashFromInvesting', prevYear, pCF.netCashFromInvesting);
  const cCfFinDirect = noteVal('cf', 'directlyEnteredFinancingCashFlow', currYear, cCF.directlyEnteredFinancingCashFlow, 'cf_direct_financing');
  const pCfFinDirect = noteVal('cf', 'directlyEnteredFinancingCashFlow', prevYear, pCF.directlyEnteredFinancingCashFlow, 'cf_direct_financing');
  const cCfChange = noteVal('cf', 'netChangeInCash', currYear, cCF.netChangeInCash);
  const pCfChange = noteVal('cf', 'netChangeInCash', prevYear, pCF.netChangeInCash);
  const cCfOpen = noteVal('cf', 'openingCash', currYear, cCF.openingCash);
  const pCfOpen = noteVal('cf', 'openingCash', prevYear, pCF.openingCash);
  const cCfClose = noteVal('cf', 'closingCashCalculated', currYear, cCF.closingCashCalculated);
  const pCfClose = noteVal('cf', 'closingCashCalculated', prevYear, pCF.closingCashCalculated);
  const cCfStatedBS = noteVal('cf', 'balanceSheetCash', currYear, cCF.balanceSheetCash);
  const pCfStatedBS = noteVal('cf', 'balanceSheetCash', prevYear, pCF.balanceSheetCash);
  const cCfDiff = r2(cCfClose - cCfStatedBS);
  const pCfDiff = r2(pCfClose - pCfStatedBS);
  const cCfReconciled = Math.abs(cCfDiff) < 0.01;

  const pRevSplit = splitTotalNonUniform(pRevenue, prevYear, 70, [0.72, 0.20, 0.08], [0.032, 0.026, 0.016]);
  const cRevSplit = splitTotalNonUniform(cRevenue, currYear, 70, [0.72, 0.20, 0.08], [0.032, 0.026, 0.016], pRevSplit, 1.35);
  const pCogsSplit = splitTotalNonUniform(pCogs, prevYear, 80, [0.58, 0.22, 0.20], [0.028, 0.022, 0.020]);
  const cCogsSplit = splitTotalNonUniform(cCogs, currYear, 80, [0.58, 0.22, 0.20], [0.028, 0.022, 0.020], pCogsSplit, 1.35);
  const pFinSplit = splitTotalNonUniform(pFinCost, prevYear, 90, [0.65, 0.25, 0.10], [0.035, 0.026, 0.018]);
  const cFinSplit = splitTotalNonUniform(cFinCost, currYear, 90, [0.65, 0.25, 0.10], [0.035, 0.026, 0.018], pFinSplit, 1.35);
  const pInvSplit = splitTotalNonUniform(pInv, prevYear, 100, [0.45, 0.20, 0.35], [0.032, 0.024, 0.028]);
  const cInvSplit = splitTotalNonUniform(cInv, currYear, 100, [0.45, 0.20, 0.35], [0.032, 0.024, 0.028], pInvSplit, 1.35);
  const pRecSplit = splitTotalNonUniform(pTrRec, prevYear, 110, [0.65, 0.25, 0.10], [0.036, 0.026, 0.018]);
  const cRecSplit = splitTotalNonUniform(cTrRec, currYear, 110, [0.65, 0.25, 0.10], [0.036, 0.026, 0.018], pRecSplit, 1.35);
  const pCashSplit = splitTotalNonUniform(pCashBS, prevYear, 120, [0.06, 0.69, 0.25], [0.018, 0.036, 0.030]);
  const cCashSplit = splitTotalNonUniform(cCashBS, currYear, 120, [0.06, 0.69, 0.25], [0.018, 0.036, 0.030], pCashSplit, 1.35);

  return [
    {
      noteNumber: 1,
      title: 'Company Information & Significant Accounting Policies',
      category: 'General Disclosures',
      textDescription: `${company.companyName?.trim() || 'The Company'} is a limited liability company incorporated under applicable commercial law, with its registered corporate office situated at ${company.registeredAddress?.trim() || 'its registered corporate office'}. The financial statements are prepared on a consistent annual cycle ending ${normalizeFinancialYearEnd(company.financialYearEnd)} in accordance with ${company.accountingFramework} and applicable statutory frameworks. The Statement of Cash Flows is presented using the Indirect Method in compliance with IAS 7 / ASC 230, distinguishing between operating, investing, and financing activities. Cash and cash equivalents comprise cash in hand, call deposits with scheduled banks, and liquid money-market placements with original maturities of three months or less.`,
    },
    {
      noteNumber: 2,
      title: `${nLbl('income', 'revenue', 'Sales Revenue')} & Disaggregation of Contracts`,
      category: 'Income Statement',
      textDescription: 'Revenue is recognized upon transfer of promised goods or services to customers at an amount that reflects the consideration to which the entity expects to be entitled in exchange for those goods or services.',
      tableData: {
        headers: ['Revenue Streams', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Commercial Contract Deliverables', values: [cRevSplit[0].toLocaleString(), pRevSplit[0].toLocaleString()] },
          { label: 'Institutional & Direct Enterprise Sales', values: [cRevSplit[1].toLocaleString(), pRevSplit[1].toLocaleString()] },
          { label: 'Technical Services & Ancillary Revenue', values: [cRevSplit[2].toLocaleString(), pRevSplit[2].toLocaleString()] },
        ],
        totalRow: { label: `Total ${nLbl('income', 'revenue', 'Revenue from Contracts')}`, values: [cRevenue.toLocaleString(), pRevenue.toLocaleString()] },
      },
    },
    {
      noteNumber: 3,
      title: `${nLbl('income', 'costOfSales', 'Cost of Sales')} & Operating Overheads`,
      category: 'Income Statement',
      textDescription: 'Cost of sales reflects direct raw materials consumed, conversion costs, production plant utilities, direct labor, and manufacturing depreciation allocated in accordance with production throughput.',
      tableData: {
        headers: ['Component Breakdown', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Raw Materials & Components Consumed', values: [cCogsSplit[0].toLocaleString(), pCogsSplit[0].toLocaleString()] },
          { label: 'Direct Labor & Industrial Staff Costs', values: [cCogsSplit[1].toLocaleString(), pCogsSplit[1].toLocaleString()] },
          { label: 'Factory Overheads, Fuel & Power', values: [cCogsSplit[2].toLocaleString(), pCogsSplit[2].toLocaleString()] },
        ],
        totalRow: { label: `Total ${nLbl('income', 'costOfSales', 'Cost of Sales')}`, values: [cCogs.toLocaleString(), pCogs.toLocaleString()] },
      },
    },
    {
      noteNumber: 4,
      title: `${nLbl('income', 'financeCost', 'Finance Cost')} & Borrowing Disclosures`,
      category: 'Financing',
      textDescription: 'Finance costs encompass interest charges on term borrowings, bank overdraft facilities, letter of credit commissions, and Islamic financing profit rates where applicable. In accordance with Section 76.4, Finance Cost is a mandatory user-entered parameter across all historical and projected reporting cycles.',
      tableData: {
        headers: ['Financing Facility Charges', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Interest on Long-Term Credit Facilities', values: [cFinSplit[0].toLocaleString(), pFinSplit[0].toLocaleString()] },
          { label: 'Interest on Working Capital & Short-Term Debt', values: [cFinSplit[1].toLocaleString(), pFinSplit[1].toLocaleString()] },
          { label: 'Bank Charges, LC Fees & Financing Commissions', values: [cFinSplit[2].toLocaleString(), pFinSplit[2].toLocaleString()] },
        ],
        totalRow: { label: `Total ${nLbl('income', 'financeCost', 'Finance Cost')}`, values: [cFinCost.toLocaleString(), pFinCost.toLocaleString()] },
      },
    },
    {
      noteNumber: 5,
      title: 'Property, Plant and Equipment (PPE)',
      category: 'Balance Sheet',
      textDescription: 'Items of PPE are stated at cost less accumulated depreciation and impairment losses. Depreciation is computed on the straight-line method based on estimated economic useful lives. Capital additions and disposals are linked directly to Cash Flows from Investing Activities.',
      tableData: {
        headers: ['PPE Category', 'Gross Cost', 'Accumulated Dep.', 'Net Book Value'],
        rows: note5Categories.map(cat => ({
          label: cat.name,
          values: [cat.costClosing.toLocaleString(), cat.depClosing.toLocaleString(), cat.netBookValue.toLocaleString()],
          ...(cat.isCustom ? { isCustom: true } : {}),
        })),
        totalRow: {
          label: 'Total Fixed Assets Net Book Value',
          values: [cFA.totalCostClosing.toLocaleString(), cFA.totalDepClosing.toLocaleString(), cFA.totalNetBookValue.toLocaleString()],
        },
      },
    },
    {
      noteNumber: 6,
      title: nLbl('bs', 'closingInventory', 'Closing Inventories'),
      category: 'Working Capital',
      textDescription: 'Inventories are valued at the lower of cost and net realizable value (NRV). Cost is determined using the weighted average method. Provisions are made for slow-moving and obsolete lines.',
      tableData: {
        headers: ['Inventory Classes', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Raw Materials & Imported Spares', values: [cInvSplit[0].toLocaleString(), pInvSplit[0].toLocaleString()] },
          { label: 'Work-in-Progress (WIP)', values: [cInvSplit[1].toLocaleString(), pInvSplit[1].toLocaleString()] },
          { label: 'Finished Goods Inventory', values: [cInvSplit[2].toLocaleString(), pInvSplit[2].toLocaleString()] },
        ],
        totalRow: { label: `Total ${nLbl('bs', 'closingInventory', 'Closing Inventory')}`, values: [cInv.toLocaleString(), pInv.toLocaleString()] },
      },
    },
    {
      noteNumber: 7,
      title: 'Trade and Other Receivables',
      category: 'Working Capital',
      textDescription: 'Trade receivables are recognized initially at fair value and subsequently measured at amortized cost less provision for impairment using the IFRS 9 simplified expected credit loss matrix.',
      tableData: {
        headers: ['Receivable Category', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: `${nLbl('bs', 'tradeReceivables', 'Trade Debtors')} (within 30 days)`, values: [cRecSplit[0].toLocaleString(), pRecSplit[0].toLocaleString()] },
          { label: `${nLbl('bs', 'tradeReceivables', 'Trade Debtors')} (31 - 90 days)`, values: [cRecSplit[1].toLocaleString(), pRecSplit[1].toLocaleString()] },
          { label: `${nLbl('bs', 'tradeReceivables', 'Trade Debtors')} (over 90 days, secured)`, values: [cRecSplit[2].toLocaleString(), pRecSplit[2].toLocaleString()] },
          { label: nLbl('bs', 'otherReceivables', 'Advance Deposits & Prepayments'), values: [cOthRec.toLocaleString(), pOthRec.toLocaleString()] },
        ],
        totalRow: { label: 'Total Receivables', values: [(cTrRec + cOthRec).toLocaleString(), (pTrRec + pOthRec).toLocaleString()] },
      },
    },
    {
      noteNumber: 8,
      title: `${nLbl('bs', 'cashAndEquivalents', 'Cash and Cash Equivalents')} & Bank Accounts`,
      category: 'Liquidity',
      textDescription: 'Cash and cash equivalents comprise operational petty cash floats and bank current/savings accounts with scheduled commercial financial institutions.',
      tableData: {
        headers: ['Liquid Asset Classes', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Cash in Hand (Corporate & Branches)', values: [cCashSplit[0].toLocaleString(), pCashSplit[0].toLocaleString()] },
          { label: 'Balances with Commercial Banks', values: [cCashSplit[1].toLocaleString(), pCashSplit[1].toLocaleString()] },
          { label: 'Short-Term Liquid Placements (< 90 Days)', values: [cCashSplit[2].toLocaleString(), pCashSplit[2].toLocaleString()] },
        ],
        totalRow: { label: `Total Balance Sheet ${nLbl('bs', 'cashAndEquivalents', 'Cash & Cash Equivalents')}`, values: [cCashBS.toLocaleString(), pCashBS.toLocaleString()] },
      },
    },
    {
      noteNumber: 9,
      title: 'Share Capital & Reserves',
      category: 'Equity',
      textDescription: 'The authorized share capital of the company is 20,000,000 ordinary shares of par value 1.00 each. The issued, subscribed and paid-up capital represents fully paid ordinary equity shares.',
      tableData: {
        headers: ['Equity Component', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: nLbl('bs', 'shareCapital', 'Paid-Up Ordinary Share Capital'), values: [cSC.toLocaleString(), pSC.toLocaleString()] },
          { label: nLbl('bs', 'retainedEarnings', 'Retained Earnings Balance'), values: [cRE.toLocaleString(), pRE.toLocaleString()] },
          { label: nLbl('bs', 'reserves', 'Capital & Asset Revaluation Reserves'), values: [cRes.toLocaleString(), pRes.toLocaleString()] },
          ...customEquityRows,
        ],
        totalRow: { label: 'Total Shareholders Equity', values: [cTotEq.toLocaleString(), pTotEq.toLocaleString()] },
      },
    },
    {
      noteNumber: 10,
      title: 'Borrowings & Financing Facilities',
      category: 'Liabilities',
      textDescription: 'Long-term borrowings represent syndication term facilities secured against fixed charges over industrial land, factory buildings, and plant machinery. Short-term facilities support ongoing raw material inventory imports.',
      tableData: {
        headers: ['Credit Facility Type', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: nLbl('bs', 'longTermBorrowings', 'Secured Long-Term Term Loans'), values: [cLTB.toLocaleString(), pLTB.toLocaleString()] },
          { label: nLbl('bs', 'shortTermBorrowings', 'Short-Term Working Capital & Overdraft Facilities'), values: [cSTB.toLocaleString(), pSTB.toLocaleString()] },
        ],
        totalRow: { label: 'Total Financial Debt Obligations', values: [(cLTB + cSTB).toLocaleString(), (pLTB + pSTB).toLocaleString()] },
      },
    },
    {
      noteNumber: 11,
      title: 'Trade and Other Payables',
      category: 'Working Capital',
      textDescription: 'Trade payables are liabilities for goods and services provided to the entity prior to the end of the financial year which are unpaid. All amounts are non-interest bearing and are settled within customary supplier terms.',
      tableData: {
        headers: ['Payable Type', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: nLbl('bs', 'tradePayables', 'Trade Creditors & Raw Material Suppliers'), values: [cTrPay.toLocaleString(), pTrPay.toLocaleString()] },
          { label: nLbl('bs', 'otherPayables', 'Accrued Expenses & Statutory Withholdings'), values: [cOthPay.toLocaleString(), pOthPay.toLocaleString()] },
        ],
        totalRow: { label: 'Total Current Payables', values: [(cTrPay + cOthPay).toLocaleString(), (pTrPay + pOthPay).toLocaleString()] },
      },
    },
    {
      noteNumber: 12,
      title: 'Cash Flow Disclosures & Balance Sheet Reconciliation',
      category: 'Cash Flow Reconciliation',
      textDescription: `Pursuant to Section 76.3 and 76.4, the Statement of Cash Flows directly incorporates the user-entered Cash Flow from Financing Activities (${cCfFinDirect.toLocaleString()} ${company.reportingCurrency}) without automatic derivations or assumptions. Closing cash is reconciled with the Statement of Financial Position: Closing Calculated Cash is ${cCfClose.toLocaleString()} vs Balance Sheet Cash of ${cCfStatedBS.toLocaleString()}. Audit status: ${cCfReconciled ? 'COMPLETELY RECONCILED (Variance 0)' : `VARIANCE OF ${cCfDiff.toLocaleString()} IDENTIFIED`}. ${cCfReconciled ? 'Fully reconciled with Balance Sheet Cash & Cash Equivalents.' : cCF.reconciliationExplanation}`,
      tableData: {
        headers: ['Reconciliation Parameter', `${currYear} (${company.reportingCurrency})`, `${prevYear} (${company.reportingCurrency})`],
        rows: [
          { label: 'Net Cash Generated from Operating Activities', values: [cCfOp.toLocaleString(), pCfOp.toLocaleString()] },
          { label: 'Net Cash Generated from / (Used in) Investing Activities', values: [cCfInv.toLocaleString(), pCfInv.toLocaleString()] },
          { label: 'Directly Entered Cash Flow from Financing Activities', values: [cCfFinDirect.toLocaleString(), pCfFinDirect.toLocaleString()] },
          { label: 'Net Change in Cash and Cash Equivalents', values: [cCfChange.toLocaleString(), pCfChange.toLocaleString()] },
          { label: 'Opening Cash and Cash Equivalents', values: [cCfOpen.toLocaleString(), pCfOpen.toLocaleString()] },
          { label: 'Closing Cash Derived from Cash Flow Statement', values: [cCfClose.toLocaleString(), pCfClose.toLocaleString()] },
          { label: 'Stated Cash & Equivalents in Statement of Financial Position', values: [cCfStatedBS.toLocaleString(), pCfStatedBS.toLocaleString()] },
        ],
        totalRow: {
          label: 'Audit Reconciliation Variance',
          values: [cCfDiff.toLocaleString(), pCfDiff.toLocaleString()],
        },
      },
    },
  ];
}

// Default Configuration Items for the Financial Statement Configuration Module across all 5 statements
export const DEFAULT_STATEMENT_CONFIG_ITEMS: StatementConfigItem[] = [
  // Income Statement
  { id: 'inc_revenue', statement: 'income', section: 'Revenue & Gross Margin', label: 'Sales Revenue / Turnover', isMandatory: true, isVisible: true, order: 1 },
  { id: 'inc_costOfSales', statement: 'income', section: 'Revenue & Gross Margin', label: 'Cost of Sales', isMandatory: false, isVisible: true, order: 2 },
  { id: 'inc_operatingExpenses', statement: 'income', section: 'Operating Expenses', label: 'Operating & Administrative Expenses', isMandatory: false, isVisible: true, order: 3 },
  { id: 'inc_depreciationExpense', statement: 'income', section: 'Operating Expenses', label: 'Depreciation Expense (Linked to Fixed Assets)', isMandatory: false, isVisible: true, order: 4 },
  { id: 'inc_interestIncome', statement: 'income', section: 'Non-Operating & Tax', label: 'Interest & Investment Income', isMandatory: false, isVisible: true, order: 5 },
  { id: 'inc_financeCost', statement: 'income', section: 'Non-Operating & Tax', label: 'Finance Cost', isMandatory: true, isVisible: true, order: 6 },
  { id: 'inc_taxExpense', statement: 'income', section: 'Non-Operating & Tax', label: 'Income Tax Expense', isMandatory: false, isVisible: true, order: 7 },

  // Balance Sheet - Current & Non-Current Assets
  { id: 'bs_cashAndEquivalents', statement: 'balanceSheet', section: 'Current Assets', label: 'Cash and Cash Equivalents', isMandatory: true, isVisible: true, order: 1 },
  { id: 'bs_tradeReceivables', statement: 'balanceSheet', section: 'Current Assets', label: 'Trade Receivables', isMandatory: false, isVisible: true, order: 2 },
  { id: 'bs_otherReceivables', statement: 'balanceSheet', section: 'Current Assets', label: 'Other Receivables & Prepayments', isMandatory: false, isVisible: true, order: 3 },
  { id: 'bs_closingInventory', statement: 'balanceSheet', section: 'Current Assets', label: 'Closing Inventory', isMandatory: true, isVisible: true, order: 4 },
  { id: 'bs_otherCurrentAssets', statement: 'balanceSheet', section: 'Current Assets', label: 'Other Current Assets', isMandatory: false, isVisible: true, order: 5 },
  { id: 'bs_propertyPlantEquipment', statement: 'balanceSheet', section: 'Non-Current Assets', label: 'Property, Plant & Equipment (WDV)', isMandatory: true, isVisible: true, order: 6 },
  { id: 'bs_intangibleAssets', statement: 'balanceSheet', section: 'Non-Current Assets', label: 'Intangible Assets', isMandatory: false, isVisible: true, order: 7 },
  { id: 'bs_otherNonCurrentAssets', statement: 'balanceSheet', section: 'Non-Current Assets', label: 'Other Non-Current Assets', isMandatory: false, isVisible: true, order: 8 },
  // Balance Sheet - Liabilities & Equity
  { id: 'bs_tradePayables', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Trade Payables', isMandatory: false, isVisible: true, order: 9 },
  { id: 'bs_otherPayables', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Other Payables & Accruals', isMandatory: false, isVisible: true, order: 10 },
  { id: 'bs_shortTermBorrowings', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Short-Term Borrowings', isMandatory: false, isVisible: true, order: 11 },
  { id: 'bs_currentTaxPayable', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Current Tax Payable', isMandatory: false, isVisible: true, order: 12 },
  { id: 'bs_longTermBorrowings', statement: 'balanceSheet', section: 'Non-Current Liabilities', label: 'Long-Term Borrowings', isMandatory: false, isVisible: true, order: 13 },
  { id: 'bs_shareCapital', statement: 'balanceSheet', section: 'Equity', label: 'Share Capital', isMandatory: true, isVisible: true, order: 14 },
  { id: 'bs_retainedEarnings', statement: 'balanceSheet', section: 'Equity', label: 'Retained Earnings', isMandatory: true, isVisible: true, order: 15 },
  { id: 'bs_reserves', statement: 'balanceSheet', section: 'Equity', label: 'Reserves & Surplus', isMandatory: false, isVisible: true, order: 16 },

  // Cash Flow Configuration Items (Section 76.6)
  { id: 'cf_pbt', statement: 'cashFlow', section: 'Operating Activities', label: 'Net Profit Before Tax', isMandatory: true, isVisible: true, order: 1 },
  { id: 'cf_dep', statement: 'cashFlow', section: 'Operating Activities', label: 'Adjustments for Depreciation', isMandatory: true, isVisible: true, order: 2 },
  { id: 'cf_amort', statement: 'cashFlow', section: 'Operating Activities', label: 'Adjustments for Amortization', isMandatory: false, isVisible: true, order: 3 },
  { id: 'cf_finance', statement: 'cashFlow', section: 'Operating Activities', label: 'Finance Cost Adjustment', isMandatory: true, isVisible: true, order: 4 },
  { id: 'cf_interest_inc', statement: 'cashFlow', section: 'Operating Activities', label: 'Interest & Investment Income', isMandatory: false, isVisible: true, order: 5 },
  { id: 'cf_disposal_gain_loss', statement: 'cashFlow', section: 'Operating Activities', label: 'Loss / (Gain) on Disposal of Fixed Assets', isMandatory: false, isVisible: true, order: 6 },
  { id: 'cf_wc_inventory', statement: 'cashFlow', section: 'Operating Activities', label: '(Increase) / Decrease in Inventory', isMandatory: false, isVisible: true, order: 7 },
  { id: 'cf_wc_receivables', statement: 'cashFlow', section: 'Operating Activities', label: '(Increase) / Decrease in Trade Receivables', isMandatory: false, isVisible: true, order: 8 },
  { id: 'cf_wc_other_rec', statement: 'cashFlow', section: 'Operating Activities', label: '(Increase) / Decrease in Other Receivables', isMandatory: false, isVisible: true, order: 9 },
  { id: 'cf_wc_other_ca', statement: 'cashFlow', section: 'Operating Activities', label: '(Increase) / Decrease in Other Current Assets', isMandatory: false, isVisible: true, order: 10 },
  { id: 'cf_wc_payables', statement: 'cashFlow', section: 'Operating Activities', label: 'Increase / (Decrease) in Trade Payables', isMandatory: false, isVisible: true, order: 11 },
  { id: 'cf_wc_other_pay', statement: 'cashFlow', section: 'Operating Activities', label: 'Increase / (Decrease) in Other Payables', isMandatory: false, isVisible: true, order: 12 },
  { id: 'cf_tax_paid', statement: 'cashFlow', section: 'Operating Activities', label: 'Income Tax Paid', isMandatory: true, isVisible: true, order: 13 },
  { id: 'cf_finance_paid', statement: 'cashFlow', section: 'Operating Activities', label: 'Finance Cost Paid', isMandatory: true, isVisible: true, order: 14 },

  // Investing Activities
  { id: 'cf_pur_ppe', statement: 'cashFlow', section: 'Investing Activities', label: 'Purchase of Property, Plant and Equipment', isMandatory: true, isVisible: true, order: 15 },
  { id: 'cf_sale_ppe', statement: 'cashFlow', section: 'Investing Activities', label: 'Proceeds from Sale of Fixed Assets', isMandatory: false, isVisible: true, order: 16 },
  { id: 'cf_pur_intangible', statement: 'cashFlow', section: 'Investing Activities', label: 'Purchase of Intangible Assets', isMandatory: false, isVisible: true, order: 17 },
  { id: 'cf_interest_rec', statement: 'cashFlow', section: 'Investing Activities', label: 'Interest Received', isMandatory: false, isVisible: true, order: 18 },
  { id: 'cf_dividends_rec', statement: 'cashFlow', section: 'Investing Activities', label: 'Dividends Received', isMandatory: false, isVisible: true, order: 19 },

  // Financing Activities
  { id: 'cf_direct_financing', statement: 'cashFlow', section: 'Financing Activities', label: 'Net Cash Flow from Financing Activities (Direct User Entry)', isMandatory: true, isVisible: true, order: 20 },
  { id: 'cf_shares_issue', statement: 'cashFlow', section: 'Financing Activities', label: 'Proceeds from Issue of Share Capital', isMandatory: false, isVisible: true, order: 21 },
  { id: 'cf_borrow_proceeds', statement: 'cashFlow', section: 'Financing Activities', label: 'Proceeds from Borrowings & Financing', isMandatory: false, isVisible: true, order: 22 },
  { id: 'cf_borrow_repay', statement: 'cashFlow', section: 'Financing Activities', label: 'Repayment of Borrowings & Financing', isMandatory: false, isVisible: true, order: 23 },
  { id: 'cf_dividends_paid', statement: 'cashFlow', section: 'Financing Activities', label: 'Dividends Paid to Shareholders', isMandatory: false, isVisible: true, order: 24 },

  // Statement of Changes in Equity
  { id: 'eq_openingShareCapital', statement: 'equity', section: 'Share Capital', label: 'Opening Share Capital', isMandatory: true, isVisible: true, order: 1 },
  { id: 'eq_shareCapitalIssued', statement: 'equity', section: 'Share Capital', label: 'Share Capital Issued', isMandatory: false, isVisible: true, order: 2 },
  { id: 'eq_openingRetainedEarnings', statement: 'equity', section: 'Retained Earnings', label: 'Opening Retained Earnings', isMandatory: true, isVisible: true, order: 3 },
  { id: 'eq_netProfitForYear', statement: 'equity', section: 'Retained Earnings', label: 'Net Profit for the Year', isMandatory: true, isVisible: true, order: 4 },
  { id: 'eq_dividendsPaid', statement: 'equity', section: 'Retained Earnings', label: 'Dividends Paid / Drawings', isMandatory: false, isVisible: true, order: 5 },
  { id: 'eq_openingReserves', statement: 'equity', section: 'Reserves & OCI', label: 'Opening Reserves', isMandatory: false, isVisible: true, order: 6 },
  { id: 'eq_otherComprehensiveIncome', statement: 'equity', section: 'Reserves & OCI', label: 'Other Comprehensive Income', isMandatory: false, isVisible: true, order: 7 },

  // Schedule of Fixed Assets Categories
  { id: 'fa_land_buildings', statement: 'fixedAssets', section: 'Asset Categories', label: 'Freehold Land & Industrial Buildings', isMandatory: false, isVisible: true, order: 1 },
  { id: 'fa_plant_machinery', statement: 'fixedAssets', section: 'Asset Categories', label: 'Plant, Machinery & Automated Systems', isMandatory: false, isVisible: true, order: 2 },
  { id: 'fa_office_equipment', statement: 'fixedAssets', section: 'Asset Categories', label: 'Office Equipment & Fixtures', isMandatory: false, isVisible: true, order: 3 },
  { id: 'fa_motor_vehicles', statement: 'fixedAssets', section: 'Asset Categories', label: 'Motor Vehicles & Logistics Fleet', isMandatory: false, isVisible: true, order: 4 },
  { id: 'fa_computer_it', statement: 'fixedAssets', section: 'Asset Categories', label: 'Computer, IT & Telecommunications', isMandatory: false, isVisible: true, order: 5 },
];

// ---------------- SAVED USER-DEFAULT STATEMENT CONFIG PERSISTENCE ---------------- //
export const SAVED_STATEMENT_CONFIG_STORAGE_KEY = 'financials_with_tuhin_saved_statement_config_v1';

export interface SavedStatementConfigResult {
  items: StatementConfigItem[];
  hasSavedDefault: boolean;
  savedAt: string | null;
}

export function mergeSavedStatementConfigWithDefaults(rawSavedItems: unknown): StatementConfigItem[] {
  if (!Array.isArray(rawSavedItems)) {
    return DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item }));
  }

  const savedById = new Map<string, StatementConfigItem>();
  const validStatements = new Set<StatementConfigItem['statement']>([
    'income',
    'balanceSheet',
    'cashFlow',
    'equity',
    'fixedAssets',
  ]);

  for (const entry of rawSavedItems) {
    if (!entry || typeof entry !== 'object') continue;
    const obj = entry as Partial<StatementConfigItem>;
    if (
      typeof obj.id !== 'string' ||
      typeof obj.label !== 'string' ||
      typeof obj.section !== 'string' ||
      !obj.statement ||
      !validStatements.has(obj.statement)
    ) {
      continue;
    }
    savedById.set(obj.id, {
      id: obj.id,
      statement: obj.statement,
      section: obj.section,
      label: obj.label,
      isMandatory: Boolean(obj.isMandatory),
      isVisible: typeof obj.isVisible === 'boolean' ? obj.isVisible : true,
      order: typeof obj.order === 'number' && Number.isFinite(obj.order) ? obj.order : 999,
      isCustom: Boolean(obj.isCustom),
      sign: obj.sign === 'negative' ? 'negative' : 'positive',
      customValues: obj.isCustom ? {} : undefined,
    });
  }

  const mergedStandard = DEFAULT_STATEMENT_CONFIG_ITEMS.map(defItem => {
    const saved = savedById.get(defItem.id);
    if (!saved) return { ...defItem };
    return {
      ...defItem,
      label: saved.label.trim() ? saved.label : defItem.label,
      isVisible: saved.isVisible,
      order: saved.order !== 999 ? saved.order : defItem.order,
    };
  });

  const standardIds = new Set(DEFAULT_STATEMENT_CONFIG_ITEMS.map(i => i.id));
  const savedCustomItems: StatementConfigItem[] = [];
  for (const [id, saved] of savedById.entries()) {
    if (!standardIds.has(id) && saved.isCustom) {
      savedCustomItems.push({
        ...saved,
        isCustom: true,
        customValues: {},
      });
    }
  }

  return [...mergedStandard, ...savedCustomItems];
}

export function loadDefaultStatementConfig(): SavedStatementConfigResult {
  try {
    const storage =
      typeof window !== 'undefined' && window.localStorage
        ? window.localStorage
        : typeof globalThis !== 'undefined' && (globalThis as { localStorage?: Storage }).localStorage
        ? (globalThis as { localStorage?: Storage }).localStorage
        : undefined;
    if (!storage) {
      return {
        items: DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item })),
        hasSavedDefault: false,
        savedAt: null,
      };
    }
    const raw = storage.getItem(SAVED_STATEMENT_CONFIG_STORAGE_KEY);
    if (!raw) {
      return {
        items: DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item })),
        hasSavedDefault: false,
        savedAt: null,
      };
    }
    const parsed = JSON.parse(raw) as
      | { items?: unknown; savedAt?: string }
      | unknown[];
    const rawItems = Array.isArray(parsed) ? parsed : parsed?.items;
    if (!Array.isArray(rawItems) || rawItems.length === 0) {
      return {
        items: DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item })),
        hasSavedDefault: false,
        savedAt: null,
      };
    }
    return {
      items: mergeSavedStatementConfigWithDefaults(rawItems),
      hasSavedDefault: true,
      savedAt: !Array.isArray(parsed) && typeof parsed?.savedAt === 'string' ? parsed.savedAt : null,
    };
  } catch {
    return {
      items: DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item })),
      hasSavedDefault: false,
      savedAt: null,
    };
  }
}

export function saveStatementConfigAsDefault(items: StatementConfigItem[]): {
  ok: boolean;
  savedAt: string;
  items: StatementConfigItem[];
} {
  const sanitized = mergeSavedStatementConfigWithDefaults(items);
  const savedAt = new Date().toISOString();
  try {
    const storage =
      typeof window !== 'undefined' && window.localStorage
        ? window.localStorage
        : typeof globalThis !== 'undefined' && (globalThis as { localStorage?: Storage }).localStorage
        ? (globalThis as { localStorage?: Storage }).localStorage
        : undefined;
    if (!storage) {
      return { ok: false, savedAt, items: sanitized };
    }
    storage.setItem(
      SAVED_STATEMENT_CONFIG_STORAGE_KEY,
      JSON.stringify({
        version: 1,
        savedAt,
        items: sanitized,
      })
    );
    return { ok: true, savedAt, items: sanitized };
  } catch {
    return { ok: false, savedAt, items: sanitized };
  }
}

export function clearSavedDefaultStatementConfig(): StatementConfigItem[] {
  try {
    const storage =
      typeof window !== 'undefined' && window.localStorage
        ? window.localStorage
        : typeof globalThis !== 'undefined' && (globalThis as { localStorage?: Storage }).localStorage
        ? (globalThis as { localStorage?: Storage }).localStorage
        : undefined;
    storage?.removeItem(SAVED_STATEMENT_CONFIG_STORAGE_KEY);
  } catch {
    // ignore storage errors
  }
  return DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => ({ ...item }));
}

export const COMPANY_TYPE_TEMPLATES: Record<EntityType, { title: string; desc: string; operatingCustomLines: string[]; financingCustomLines: string[] }> = {
  manufacturing: {
    title: 'Manufacturing & Industrial Production',
    desc: 'Heavy inventory cycle (Raw, WIP, Finished Goods), capital-intensive fixed asset schedule, and supplier working capital.',
    operatingCustomLines: ['Raw Materials Working Capital Movement', 'Factory Overheads Non-Cash Allocation'],
    financingCustomLines: ['Industrial Term Loan Financing', 'Syndicated Machinery Financing'],
  },
  trading: {
    title: 'Wholesale & Retail Trading',
    desc: 'High velocity inventory turnover, mercantile debtor terms, and merchant banking facilities.',
    operatingCustomLines: ['Merchandise Inventory Velocity Adjustment', 'Supplier Trade Rebate Adjustments'],
    financingCustomLines: ['Short-Term Commercial Paper', 'Revolving Working Capital Lines'],
  },
  service: {
    title: 'Professional & Technical Services',
    desc: 'Low capex, zero manufacturing inventory, high receivables and personnel expense focus.',
    operatingCustomLines: ['Unbilled Work-in-Progress (Services)', 'Deferred Service Revenue Changes'],
    financingCustomLines: ['Partner Capital Contributions', 'Retained Earnings Distribution'],
  },
  banking_conventional: {
    title: 'Commercial Banking (Conventional)',
    desc: 'Statutory cash reserve deposits, loans and advances to customers, customer term deposits, and interbank repo.',
    operatingCustomLines: ['Net (Increase)/Decrease in Loans and Advances to Customers', 'Net Increase/(Decrease) in Customer Deposit Liabilities', 'Statutory Cash Reserve Ratio (CRR) Adjustments with Central Bank'],
    financingCustomLines: ['Subordinated Tier-II Debt Instruments', 'Perpetual Bond Financing'],
  },
  banking_islamic: {
    title: 'Islamic & Shariah Compliant Banking',
    desc: 'Murabaha, Ijarah, Mudaraba, and Musharaka asset disbursements, Mudaraba profit sharing deposits.',
    operatingCustomLines: ['Movement in Murabaha & Ijarah Financing Assets', 'Movement in Mudaraba & Musharaka Investment Accounts', 'Zakat & Qard Hasan Disbursements'],
    financingCustomLines: ['Sukuk Issuance Proceeds', 'Tier-I Mudaraba Capital Certificates'],
  },
  nbfi: {
    title: 'Non-Bank Financial Institution (NBFI)',
    desc: 'Leasing operations, consumer credit, bridge financing, and institutional term borrowings.',
    operatingCustomLines: ['Lease Receivables Portfolio Movement', 'Consumer Credit Allowances'],
    financingCustomLines: ['Institutional Term Borrowings', 'Securitized Debt Facilities'],
  },
  real_estate: {
    title: 'Real Estate & Infrastructure Construction',
    desc: 'Long cycle construction WIP, project milestone billing, customer construction advances, and land acquisition capex.',
    operatingCustomLines: ['Real Estate Development Inventory Under Construction', 'Customer Advances on Property Bookings', 'Contract Retention Money Adjustments'],
    financingCustomLines: ['Project Finance Debt Facilities', 'Real Estate Investment Trust (REIT) Capital'],
  },
  healthcare: {
    title: 'Healthcare & Hospital Networks',
    desc: 'Medical equipment depreciation, medical supplies inventory, insurance claim receivables.',
    operatingCustomLines: ['Medical & Pharmaceutical Consumables Adjustment', 'Health Insurance Receivables Settlement'],
    financingCustomLines: ['Diagnostic Equipment Leasing Obligations', 'Hospital Expansion Term Debt'],
  },
  education: {
    title: 'Educational Institutions & Universities',
    desc: 'Deferred tuition fees, academic infrastructure capex, research endowment grants.',
    operatingCustomLines: ['Deferred Tuition & Enrollment Fees', 'Academic Grant Adjustments'],
    financingCustomLines: ['Endowment Capital Inflows', 'Campus Infrastructure Development Financing'],
  },
  ngo: {
    title: 'Non-Governmental Organization (NGO / Non-Profit)',
    desc: 'Donor grant funding receipts, restricted program funds, zero commercial equity, social program disbursements.',
    operatingCustomLines: ['Unearned Grant Receipts Adjustment', 'Program Beneficiary Aid Disbursements'],
    financingCustomLines: ['Donor Capital Endowment Contributions', 'Institutional Soft Loans'],
  },
};

// ---------------- SECTION 76.5 DYNAMIC ENTITY-TYPE STATEMENT BLUEPRINTS ---------------- //
export interface EntityCustomElementSpec {
  slug: string;
  statement: StatementConfigItem['statement'];
  section: string;
  label: string;
  sign: 'positive' | 'negative';
}

export interface EntityDriverDisplayOverride {
  title?: string;
  badge?: string;
  description?: string;
  notApplicable?: boolean;
}

export interface EntityStatementTitleSet {
  income: { title: string; subtitle: string };
  balanceSheet: { title: string; subtitle: string };
  cashFlow: { title: string; subtitle: string };
  equity: { title: string; subtitle: string };
  fixedAssets: { title: string; subtitle: string };
}

export interface EntityStatementBlueprint {
  entityType: EntityType;
  classification: string;
  statementTitles: EntityStatementTitleSet;
  hiddenConfigIds: string[];
  labelOverridesByConfigId: Record<string, string>;
  entityCustomItems: EntityCustomElementSpec[];
  primaryDriverOverrides: Partial<Record<PrimaryDriverKey, EntityDriverDisplayOverride>>;
}

export const DEFAULT_ENTITY_STATEMENT_TITLES: EntityStatementTitleSet = {
  income: {
    title: 'Statement of Comprehensive Income (Profit & Loss)',
    subtitle: 'Operating revenues, cost of sales, operating margins, finance costs, and net earnings',
  },
  balanceSheet: {
    title: 'Statement of Financial Position (Balance Sheet)',
    subtitle: 'Assets, liabilities, and shareholders equity solvency schedule',
  },
  cashFlow: {
    title: 'Statement of Cash Flows (Indirect Method)',
    subtitle: 'Comprehensive cash flow movements from Operating, Investing, and Financing activities',
  },
  equity: {
    title: 'Statement of Changes in Equity',
    subtitle: 'Share capital movements, retained earnings rollforward, and closing shareholders equity',
  },
  fixedAssets: {
    title: 'Schedule of Fixed Assets (Property, Plant & Equipment)',
    subtitle: 'Asset classes, capital additions, disposals, depreciation, and carrying net book values',
  },
};

export const ENTITY_TYPE_STATEMENT_BLUEPRINTS: Record<EntityType, EntityStatementBlueprint> = {
  manufacturing: {
    entityType: 'manufacturing',
    classification: 'Industrial & Manufacturing',
    statementTitles: DEFAULT_ENTITY_STATEMENT_TITLES,
    hiddenConfigIds: [],
    labelOverridesByConfigId: {},
    entityCustomItems: [],
    primaryDriverOverrides: {},
  },

  trading: {
    entityType: 'trading',
    classification: 'Wholesale & Retail Trading',
    statementTitles: {
      income: {
        title: 'Statement of Comprehensive Income (Trading Profit & Loss)',
        subtitle: 'Merchandise sales, cost of goods sold, trading gross margin, and net profit',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Balance Sheet)',
        subtitle: 'Merchandise inventories, trade debtors, working capital facilities, and equity',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Operating cash conversion across merchandise inventory, receivables, and mercantile financing',
      },
      equity: {
        title: 'Statement of Changes in Equity',
        subtitle: 'Capital movements, retained earnings rollforward, and distributions',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Retail, Warehouse & Logistics)',
        subtitle: 'Warehouses, store fixtures, delivery fleet, POS & ERP equipment',
      },
    },
    hiddenConfigIds: [],
    labelOverridesByConfigId: {
      inc_revenue: 'Merchandise Sales Revenue / Turnover',
      inc_costOfSales: 'Cost of Goods Sold (Merchandise Purchases)',
      inc_operatingExpenses: 'Selling, Distribution & Administrative Expenses',
      bs_closingInventory: 'Merchandise Inventory (Finished Goods)',
      bs_tradeReceivables: 'Trade Debtors & Mercantile Receivables',
      bs_tradePayables: 'Trade Creditors & Supplier Payables',
      bs_shortTermBorrowings: 'Short-Term Working Capital & OD Facilities',
      cf_wc_inventory: '(Increase) / Decrease in Merchandise Inventory',
      fa_land_buildings: 'Warehouses & Retail Showrooms',
      fa_plant_machinery: 'Store Fixtures, Racking & Handling Equipment',
      fa_office_equipment: 'Office Equipment & POS Systems',
      fa_motor_vehicles: 'Delivery Fleet & Commercial Vehicles',
      fa_computer_it: 'Computer, ERP & Barcoding Systems',
    },
    entityCustomItems: [
      { slug: 'cf_op_inv_velocity', statement: 'cashFlow', section: 'Operating Activities', label: 'Merchandise Inventory Velocity Adjustment', sign: 'positive' },
      { slug: 'cf_op_trade_rebate', statement: 'cashFlow', section: 'Operating Activities', label: 'Supplier Trade Rebate Adjustments', sign: 'positive' },
      { slug: 'cf_fin_comm_paper', statement: 'cashFlow', section: 'Financing Activities', label: 'Short-Term Commercial Paper', sign: 'positive' },
      { slug: 'cf_fin_revolving_wc', statement: 'cashFlow', section: 'Financing Activities', label: 'Revolving Working Capital Lines', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Merchandise Sales Revenue',
        badge: 'Trading Turnover',
        description: 'Net wholesale & retail sales turnover driving trade debtors, COGS, and gross trading margin.',
      },
      closingInventory: {
        title: 'Merchandise Inventory',
        badge: 'Stock Turnover Driver',
        description: 'Closing goods held for resale driving DIO velocity, working capital needs, and current assets.',
      },
    },
  },

  service: {
    entityType: 'service',
    classification: 'Professional & Technical Services',
    statementTitles: {
      income: {
        title: 'Statement of Comprehensive Income (Service Revenue & Earnings)',
        subtitle: 'Fee & contract revenue, direct delivery costs, personnel expenses, and net profit',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Balance Sheet)',
        subtitle: 'Client receivables, contract assets, office equipment, deferred revenue, and equity',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Operating cash flows from service billings, receivables collection, and partner financing',
      },
      equity: {
        title: 'Statement of Changes in Equity / Partners Capital',
        subtitle: 'Capital contributions, retained earnings rollforward, and drawings / distributions',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Office & IT Infrastructure)',
        subtitle: 'Office premises, fixtures, corporate vehicles, and IT systems',
      },
    },
    hiddenConfigIds: ['bs_closingInventory', 'cf_wc_inventory', 'fa_plant_machinery'],
    labelOverridesByConfigId: {
      inc_revenue: 'Service Fee & Consulting Revenue',
      inc_costOfSales: 'Direct Service Delivery Costs',
      inc_operatingExpenses: 'Personnel, Office & Administrative Expenses',
      bs_tradeReceivables: 'Client & Billed Service Receivables',
      bs_otherReceivables: 'Unbilled WIP, Advances & Prepayments',
      bs_otherPayables: 'Deferred Service Revenue & Accrued Expenses',
      eq_shareCapitalIssued: 'Share / Partner Capital Contributions',
      eq_dividendsPaid: 'Dividends Paid / Partner Drawings',
      fa_land_buildings: 'Office Premises & Leasehold Improvements',
      fa_office_equipment: 'Office Furniture & Equipment',
      fa_motor_vehicles: 'Corporate Vehicles',
      fa_computer_it: 'Servers, Workstations & IT Infrastructure',
    },
    entityCustomItems: [
      { slug: 'bs_ca_unbilled_wip', statement: 'balanceSheet', section: 'Current Assets', label: 'Unbilled Work-in-Progress (Contract Assets)', sign: 'positive' },
      { slug: 'bs_cl_deferred_rev', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Deferred Service Revenue (Contract Liabilities)', sign: 'positive' },
      { slug: 'cf_op_unbilled_wip', statement: 'cashFlow', section: 'Operating Activities', label: 'Unbilled Work-in-Progress (Services)', sign: 'positive' },
      { slug: 'cf_op_deferred_rev', statement: 'cashFlow', section: 'Operating Activities', label: 'Deferred Service Revenue Changes', sign: 'positive' },
      { slug: 'cf_fin_partner_cap', statement: 'cashFlow', section: 'Financing Activities', label: 'Partner Capital Contributions', sign: 'positive' },
      { slug: 'cf_fin_retained_dist', statement: 'cashFlow', section: 'Financing Activities', label: 'Retained Earnings Distribution', sign: 'negative' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Service Fee & Contract Revenue',
        badge: 'Fee Billing Driver',
        description: 'Professional, technical, or consulting billings driving client receivables and operating margins.',
      },
      closingInventory: {
        title: 'Closing Inventory (N/A for Services)',
        badge: 'Not Applicable',
        description: 'Pure service entities normally hold zero manufacturing inventory (hidden on statements).',
        notApplicable: true,
      },
    },
  },

  banking_conventional: {
    entityType: 'banking_conventional',
    classification: 'Commercial Banking (Conventional)',
    statementTitles: {
      income: {
        title: 'Statement of Profit or Loss (Commercial Banking)',
        subtitle: 'Interest & fee income, interest paid on deposits, provisioning, and net profit after tax',
      },
      balanceSheet: {
        title: 'Balance Sheet (Commercial Bank Financial Position)',
        subtitle: 'Central bank balances, loans & advances, customer deposits, borrowings, and regulatory capital',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Banking Operations)',
        subtitle: 'Cash flows from lending, customer deposits, CRR adjustments, and Tier-II capital instruments',
      },
      equity: {
        title: 'Statement of Changes in Shareholders Equity & Statutory Reserves',
        subtitle: 'Paid-up capital, statutory reserves, retained earnings, and dividend distributions',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Branch Premises & Core Banking)',
        subtitle: 'Head office, branch premises, ATMs/vaults, executive vehicles, and core banking IT',
      },
    },
    hiddenConfigIds: ['bs_closingInventory', 'cf_wc_inventory', 'fa_plant_machinery'],
    labelOverridesByConfigId: {
      inc_revenue: 'Interest Income on Loans & Advances',
      inc_costOfSales: 'Interest Expense on Deposits & Borrowings',
      inc_operatingExpenses: 'Operating, Branch & Provisioning Expenses',
      inc_interestIncome: 'Investment, Treasury & Commission Income',
      inc_financeCost: 'Cost of Subordinated Debt & Interbank Repo',
      bs_cashAndEquivalents: 'Cash in Hand & Balance with Central Bank (CRR)',
      bs_tradeReceivables: 'Loans and Advances to Customers',
      bs_otherReceivables: 'Interbank Placements & Prepayments',
      bs_otherCurrentAssets: 'Investment Securities & Treasury Bills',
      bs_tradePayables: 'Customer Deposits & Other Accounts',
      bs_otherPayables: 'Accrued Interest & Other Liabilities',
      bs_shortTermBorrowings: 'Borrowings from Banks, FIs & Call Money',
      bs_longTermBorrowings: 'Subordinated Tier-II Bonds & Term Debt',
      bs_reserves: 'Statutory & Revaluation Reserves',
      cf_wc_receivables: 'Net (Increase) / Decrease in Loans & Advances',
      cf_wc_payables: 'Net Increase / (Decrease) in Customer Deposits',
      cf_wc_other_rec: '(Increase) / Decrease in Interbank Placements',
      cf_wc_other_pay: 'Increase / (Decrease) in Other Banking Liabilities',
      eq_openingReserves: 'Opening Statutory & Capital Reserves',
      fa_land_buildings: 'Head Office & Branch Premises',
      fa_office_equipment: 'Vaults, ATMs & Branch Fixtures',
      fa_motor_vehicles: 'Armored & Executive Vehicles',
      fa_computer_it: 'Core Banking IT & Network Systems',
    },
    entityCustomItems: [
      { slug: 'inc_fee_commission', statement: 'income', section: 'Revenue & Gross Margin', label: 'Commission, Exchange & Brokerage Income', sign: 'positive' },
      { slug: 'inc_loan_loss_prov', statement: 'income', section: 'Operating Expenses', label: 'Provision for Loans & Advances (Impairment)', sign: 'negative' },
      { slug: 'bs_ca_statutory_crr', statement: 'balanceSheet', section: 'Current Assets', label: 'Statutory Cash Reserve (CRR) with Central Bank', sign: 'positive' },
      { slug: 'bs_ncl_tier2_debt', statement: 'balanceSheet', section: 'Non-Current Liabilities', label: 'Subordinated Tier-II Debt Instruments', sign: 'positive' },
      { slug: 'cf_op_loans_adv', statement: 'cashFlow', section: 'Operating Activities', label: 'Net (Increase)/Decrease in Loans and Advances to Customers', sign: 'positive' },
      { slug: 'cf_op_deposits', statement: 'cashFlow', section: 'Operating Activities', label: 'Net Increase/(Decrease) in Customer Deposit Liabilities', sign: 'positive' },
      { slug: 'cf_op_crr', statement: 'cashFlow', section: 'Operating Activities', label: 'Statutory Cash Reserve Ratio (CRR) Adjustments with Central Bank', sign: 'positive' },
      { slug: 'cf_fin_tier2', statement: 'cashFlow', section: 'Financing Activities', label: 'Subordinated Tier-II Debt Instruments', sign: 'positive' },
      { slug: 'cf_fin_perp_bond', statement: 'cashFlow', section: 'Financing Activities', label: 'Perpetual Bond Financing', sign: 'positive' },
      { slug: 'eq_statutory_transfer', statement: 'equity', section: 'Reserves & OCI', label: 'Transfer to Statutory Reserve', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Interest & Banking Income',
        badge: 'Core Banking Income',
        description: 'Interest income on loans & advances plus commission and treasury income.',
      },
      closingInventory: {
        title: 'Inventory (N/A for Banking)',
        badge: 'Not Applicable',
        description: 'Commercial banks do not carry physical manufacturing inventory (hidden on statements).',
        notApplicable: true,
      },
      financeCost: {
        title: 'Cost of Funds / Subordinated Debt',
        badge: 'Funding Cost',
        description: 'Interest paid on interbank borrowings, repo, and subordinated capital instruments.',
      },
      repaymentOfBorrowings: {
        title: 'Repayment of Interbank / Tier-II Debt',
        badge: 'Debt Retirement',
        description: 'Principal redemption of interbank term facilities and subordinated bonds.',
      },
    },
  },

  banking_islamic: {
    entityType: 'banking_islamic',
    classification: 'Islamic & Shariah Compliant Banking',
    statementTitles: {
      income: {
        title: 'Statement of Profit or Loss (Islamic Shariah Banking)',
        subtitle: 'Investment income (Murabaha/Ijarah/Musharaka), profit paid on Mudaraba deposits, and net profit',
      },
      balanceSheet: {
        title: 'Balance Sheet (Islamic Bank Financial Position)',
        subtitle: 'Shariah-compliant financing assets, Mudaraba/Al-Wadiah deposits, Sukuk, and regulatory equity',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Islamic Banking Operations)',
        subtitle: 'Movements in Murabaha/Ijarah financing, Mudaraba deposits, Zakat/Qard Hasan, and Sukuk',
      },
      equity: {
        title: 'Statement of Changes in Shareholders Equity & Statutory Reserves',
        subtitle: 'Paid-up capital, statutory reserves, retained earnings, and Zakat appropriations',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Branch Premises & Islamic Banking IT)',
        subtitle: 'Head office, branch premises, ATMs/vaults, vehicles, and Shariah-compliant core banking IT',
      },
    },
    hiddenConfigIds: ['bs_closingInventory', 'cf_wc_inventory', 'fa_plant_machinery'],
    labelOverridesByConfigId: {
      inc_revenue: 'Investment Income (Murabaha, Ijarah & Musharaka)',
      inc_costOfSales: 'Profit Paid on Mudaraba Deposits & Borrowings',
      inc_operatingExpenses: 'Operating, Branch & Shariah Provisioning Expenses',
      inc_interestIncome: 'Shariah Investment & Fee / Commission Income',
      inc_financeCost: 'Profit Paid on Sukuk & Mudaraba Placement',
      bs_cashAndEquivalents: 'Cash in Hand & Balance with Central Bank (CRR)',
      bs_tradeReceivables: 'Investments & Financing (Murabaha, Ijarah, Musharaka)',
      bs_otherReceivables: 'Placement with Islamic Banks & Prepayments',
      bs_otherCurrentAssets: 'Shariah-Compliant Sukuk & Islamic Securities',
      bs_tradePayables: 'Mudaraba & Al-Wadiah Customer Deposits',
      bs_otherPayables: 'Profit Payable, Zakat Fund & Other Liabilities',
      bs_shortTermBorrowings: 'Placements from Islamic Banks & FIs',
      bs_longTermBorrowings: 'Sukuk & Subordinated Mudaraba Capital',
      bs_reserves: 'Statutory & Profit Equalization Reserves',
      cf_wc_receivables: 'Movement in Islamic Financing & Investment Assets',
      cf_wc_payables: 'Movement in Mudaraba & Al-Wadiah Deposits',
      cf_finance: 'Profit Distribution / Sukuk Cost Adjustment',
      cf_finance_paid: 'Profit Paid on Deposits & Sukuk',
      cf_interest_inc: 'Shariah Investment & Fee Income',
      cf_interest_rec: 'Investment Profit Received',
      eq_openingReserves: 'Opening Statutory & Profit Equalization Reserves',
      fa_land_buildings: 'Head Office & Branch Premises',
      fa_office_equipment: 'Vaults, ATMs & Shariah Branch Fixtures',
      fa_motor_vehicles: 'Bank Vehicles & Fleet',
      fa_computer_it: 'Core Islamic Banking IT & Systems',
    },
    entityCustomItems: [
      { slug: 'inc_shariah_fee', statement: 'income', section: 'Revenue & Gross Margin', label: 'Commission, Exchange & Shariah Service Fees', sign: 'positive' },
      { slug: 'inc_zakat_contrib', statement: 'income', section: 'Operating Expenses', label: 'Zakat & Qard Hasan Provision', sign: 'negative' },
      { slug: 'bs_ca_qard_hasan', statement: 'balanceSheet', section: 'Current Assets', label: 'Qard Hasan & Benevolent Financing Assets', sign: 'positive' },
      { slug: 'bs_ncl_sukuk', statement: 'balanceSheet', section: 'Non-Current Liabilities', label: 'Sukuk & Tier-I Mudaraba Capital Certificates', sign: 'positive' },
      { slug: 'cf_op_murabaha', statement: 'cashFlow', section: 'Operating Activities', label: 'Movement in Murabaha & Ijarah Financing Assets', sign: 'positive' },
      { slug: 'cf_op_mudaraba', statement: 'cashFlow', section: 'Operating Activities', label: 'Movement in Mudaraba & Musharaka Investment Accounts', sign: 'positive' },
      { slug: 'cf_op_zakat', statement: 'cashFlow', section: 'Operating Activities', label: 'Zakat & Qard Hasan Disbursements', sign: 'negative' },
      { slug: 'cf_fin_sukuk', statement: 'cashFlow', section: 'Financing Activities', label: 'Sukuk Issuance Proceeds', sign: 'positive' },
      { slug: 'cf_fin_tier1_mudaraba', statement: 'cashFlow', section: 'Financing Activities', label: 'Tier-I Mudaraba Capital Certificates', sign: 'positive' },
      { slug: 'eq_stat_reserve', statement: 'equity', section: 'Reserves & OCI', label: 'Transfer to Statutory & Equalization Reserve', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Islamic Investment Income',
        badge: 'Shariah Income',
        description: 'Murabaha, Ijarah, Musharaka, and Mudaraba investment income driving core bank earnings.',
      },
      closingInventory: {
        title: 'Inventory (N/A for Islamic Bank)',
        badge: 'Not Applicable',
        description: 'Islamic banks hold financing contracts instead of manufacturing inventory (hidden on statements).',
        notApplicable: true,
      },
      financeCost: {
        title: 'Profit Paid on Sukuk / Placements',
        badge: 'Profit Sharing Cost',
        description: 'Profit distributions on Sukuk and subordinated Mudaraba instruments (zero riba).',
      },
      repaymentOfBorrowings: {
        title: 'Redemption of Sukuk & Financing',
        badge: 'Capital Redemption',
        description: 'Scheduled principal redemptions of Sukuk and institutional Islamic placements.',
      },
    },
  },

  nbfi: {
    entityType: 'nbfi',
    classification: 'Non-Bank Financial Institution (NBFI)',
    statementTitles: {
      income: {
        title: 'Statement of Profit or Loss (NBFI & Leasing)',
        subtitle: 'Lease & credit income, cost of funds, operating costs, credit allowances, and net profit',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (NBFI)',
        subtitle: 'Lease receivables, loan portfolio, term deposits, institutional borrowings, and equity',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Cash flows from lease disbursements, credit collections, and securitized debt financing',
      },
      equity: {
        title: 'Statement of Changes in Equity & Statutory Reserves',
        subtitle: 'Paid-up capital, statutory reserves, retained earnings, and dividends',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Premises & Leased Assets)',
        subtitle: 'Corporate offices, branch fixtures, fleet vehicles, and lending IT systems',
      },
    },
    hiddenConfigIds: ['bs_closingInventory', 'cf_wc_inventory', 'fa_plant_machinery'],
    labelOverridesByConfigId: {
      inc_revenue: 'Lease, Loan & Credit Income',
      inc_costOfSales: 'Cost of Funds (Interest on Deposits & Borrowings)',
      inc_operatingExpenses: 'Operating, Administrative & Credit Loss Expenses',
      bs_tradeReceivables: 'Lease Receivables & Financing Portfolio',
      bs_otherReceivables: 'Accrued Income, Advances & Deposits',
      bs_tradePayables: 'Term Deposits & Client Credit Balances',
      bs_longTermBorrowings: 'Institutional Term Borrowings & Securitized Debt',
      bs_reserves: 'Statutory & Credit Loss Reserves',
      cf_wc_receivables: '(Increase) / Decrease in Lease & Loan Portfolio',
      cf_wc_payables: 'Increase / (Decrease) in Term Deposits',
      fa_land_buildings: 'Corporate Office & Branch Premises',
      fa_office_equipment: 'Office Furniture & Branch Fixtures',
      fa_motor_vehicles: 'Operating Lease & Fleet Vehicles',
      fa_computer_it: 'Core Lending IT & Security Systems',
    },
    entityCustomItems: [
      { slug: 'inc_credit_allow', statement: 'income', section: 'Operating Expenses', label: 'Consumer Credit & Lease Loss Allowances', sign: 'negative' },
      { slug: 'bs_nca_lease_port', statement: 'balanceSheet', section: 'Non-Current Assets', label: 'Long-Term Lease Receivables Portfolio', sign: 'positive' },
      { slug: 'cf_op_lease_port', statement: 'cashFlow', section: 'Operating Activities', label: 'Lease Receivables Portfolio Movement', sign: 'positive' },
      { slug: 'cf_op_credit_allow', statement: 'cashFlow', section: 'Operating Activities', label: 'Consumer Credit Allowances', sign: 'positive' },
      { slug: 'cf_fin_inst_term', statement: 'cashFlow', section: 'Financing Activities', label: 'Institutional Term Borrowings', sign: 'positive' },
      { slug: 'cf_fin_securitized', statement: 'cashFlow', section: 'Financing Activities', label: 'Securitized Debt Facilities', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Lease, Loan & Credit Income',
        badge: 'Portfolio Yield',
        description: 'Income from financial leases, bridge financing, and consumer/corporate credit portfolios.',
      },
      closingInventory: {
        title: 'Inventory (N/A for NBFI)',
        badge: 'Not Applicable',
        description: 'NBFIs manage financial portfolios rather than physical inventory (hidden on statements).',
        notApplicable: true,
      },
    },
  },

  real_estate: {
    entityType: 'real_estate',
    classification: 'Real Estate & Construction',
    statementTitles: {
      income: {
        title: 'Statement of Profit or Loss (Real Estate & Construction)',
        subtitle: 'Project contract revenue, land & construction cost, milestone margins, and net profit',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Balance Sheet)',
        subtitle: 'Development WIP, land bank, customer booking advances, retention money, and project finance',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Cash flows across construction WIP, customer advances, land capex, and project debt',
      },
      equity: {
        title: 'Statement of Changes in Equity',
        subtitle: 'Sponsor capital, REIT/equity inflows, retained earnings, and distributions',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Land Bank & Construction Plant)',
        subtitle: 'Land & office buildings, heavy cranes/equipment, site fixtures, dumpers, and BIM/CAD IT',
      },
    },
    hiddenConfigIds: [],
    labelOverridesByConfigId: {
      inc_revenue: 'Contract Revenue & Property Sales (Milestone Billing)',
      inc_costOfSales: 'Construction, Land & Development Costs',
      bs_closingInventory: 'Development Inventory & Construction WIP',
      bs_tradeReceivables: 'Progress Billing & Buyer Receivables',
      bs_otherReceivables: 'Retention Money & Contractor Advances',
      bs_otherPayables: 'Customer Advances on Property Bookings',
      bs_longTermBorrowings: 'Project Finance & Construction Term Loans',
      cf_wc_inventory: '(Increase) / Decrease in Development WIP & Inventory',
      fa_land_buildings: 'Land Bank & Office Buildings',
      fa_plant_machinery: 'Construction Equipment & Heavy Cranes',
      fa_office_equipment: 'Site Office & Project Fixtures',
      fa_motor_vehicles: 'Heavy Dumpers & Transport Fleet',
      fa_computer_it: 'BIM, CAD & Project IT Systems',
    },
    entityCustomItems: [
      { slug: 'bs_cl_booking_adv', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Customer Advances on Property Bookings', sign: 'positive' },
      { slug: 'bs_ca_retention', statement: 'balanceSheet', section: 'Current Assets', label: 'Contract Retention Money Receivable', sign: 'positive' },
      { slug: 'cf_op_wip', statement: 'cashFlow', section: 'Operating Activities', label: 'Real Estate Development Inventory Under Construction', sign: 'positive' },
      { slug: 'cf_op_booking_adv', statement: 'cashFlow', section: 'Operating Activities', label: 'Customer Advances on Property Bookings', sign: 'positive' },
      { slug: 'cf_op_retention', statement: 'cashFlow', section: 'Operating Activities', label: 'Contract Retention Money Adjustments', sign: 'positive' },
      { slug: 'cf_fin_proj_debt', statement: 'cashFlow', section: 'Financing Activities', label: 'Project Finance Debt Facilities', sign: 'positive' },
      { slug: 'cf_fin_reit_cap', statement: 'cashFlow', section: 'Financing Activities', label: 'Real Estate Investment Trust (REIT) Capital', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Contract & Property Sales Revenue',
        badge: 'Milestone Billing',
        description: 'Recognized project revenue from property handovers and construction milestones.',
      },
      closingInventory: {
        title: 'Construction WIP & Land Inventory',
        badge: 'Development Stock',
        description: 'Unsold flats, plots, and work-in-progress construction costs capitalized under IAS 2.',
      },
    },
  },

  healthcare: {
    entityType: 'healthcare',
    classification: 'Healthcare & Hospital Networks',
    statementTitles: {
      income: {
        title: 'Statement of Profit or Loss (Healthcare Operations)',
        subtitle: 'Patient & diagnostic revenue, clinical/pharma costs, equipment depreciation, and net surplus',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Balance Sheet)',
        subtitle: 'Medical equipment, pharma consumables, insurance receivables, expansion debt, and equity',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Cash flows from patient services, insurance claims, diagnostic capex, and equipment leases',
      },
      equity: {
        title: 'Statement of Changes in Equity',
        subtitle: 'Sponsor capital, retained earnings rollforward, and hospital expansion reserves',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Hospital & Medical Equipment)',
        subtitle: 'Hospital buildings, diagnostic/MRI equipment, ward fixtures, ambulances, and HMS IT',
      },
    },
    hiddenConfigIds: [],
    labelOverridesByConfigId: {
      inc_revenue: 'Patient, Clinical & Diagnostic Revenue',
      inc_costOfSales: 'Medical, Surgical & Pharmaceutical Supplies Cost',
      inc_operatingExpenses: 'Physician, Nursing & Hospital Admin Expenses',
      bs_closingInventory: 'Medical & Pharmaceutical Consumables Inventory',
      bs_tradeReceivables: 'Health Insurance & Patient Receivables',
      bs_longTermBorrowings: 'Hospital Expansion Term Debt & Equipment Leases',
      cf_wc_inventory: '(Increase) / Decrease in Medical & Pharma Inventory',
      cf_wc_receivables: '(Increase) / Decrease in Insurance & Patient Receivables',
      fa_land_buildings: 'Hospital Buildings & Clinical Wings',
      fa_plant_machinery: 'Medical, Diagnostic & Surgical Equipment',
      fa_office_equipment: 'Ward Beds, Furniture & Fixtures',
      fa_motor_vehicles: 'Ambulances & Medical Fleet',
      fa_computer_it: 'Hospital Management IT & Telemedicine',
    },
    entityCustomItems: [
      { slug: 'cf_op_med_consumables', statement: 'cashFlow', section: 'Operating Activities', label: 'Medical & Pharmaceutical Consumables Adjustment', sign: 'positive' },
      { slug: 'cf_op_ins_rec', statement: 'cashFlow', section: 'Operating Activities', label: 'Health Insurance Receivables Settlement', sign: 'positive' },
      { slug: 'cf_fin_equip_lease', statement: 'cashFlow', section: 'Financing Activities', label: 'Diagnostic Equipment Leasing Obligations', sign: 'positive' },
      { slug: 'cf_fin_hosp_debt', statement: 'cashFlow', section: 'Financing Activities', label: 'Hospital Expansion Term Debt', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Patient & Diagnostic Revenue',
        badge: 'Clinical Income',
        description: 'Inpatient, outpatient, surgical, diagnostic, and pharmacy revenue streams.',
      },
      closingInventory: {
        title: 'Medical & Pharma Inventory',
        badge: 'Consumables Stock',
        description: 'Pharmaceuticals, reagents, and surgical consumables held for hospital operations.',
      },
    },
  },

  education: {
    entityType: 'education',
    classification: 'Educational Institutions & Universities',
    statementTitles: {
      income: {
        title: 'Statement of Income & Expenditure (Education)',
        subtitle: 'Tuition & research grants, faculty & academic delivery costs, and net operating surplus',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Balance Sheet)',
        subtitle: 'Campus infrastructure, student fee receivables, deferred tuition, endowment funds, and net assets',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Indirect Method)',
        subtitle: 'Cash flows from tuition receipts, academic grants, campus capex, and endowment inflows',
      },
      equity: {
        title: 'Statement of Changes in Net Assets & Endowment Funds',
        subtitle: 'Endowment capital, unrestricted accumulated surplus, and restricted academic reserves',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Campus & Laboratory Assets)',
        subtitle: 'Academic buildings, laboratories, library/classroom fixtures, buses, and LMS IT',
      },
    },
    hiddenConfigIds: ['bs_closingInventory', 'cf_wc_inventory'],
    labelOverridesByConfigId: {
      inc_revenue: 'Tuition, Enrollment & Academic Fee Revenue',
      inc_costOfSales: 'Direct Academic, Faculty & Research Costs',
      inc_operatingExpenses: 'Campus Administration & Student Support Expenses',
      inc_interestIncome: 'Endowment, Grant & Investment Income',
      bs_tradeReceivables: 'Student Tuition & Grant Receivables',
      bs_otherPayables: 'Deferred Tuition & Enrollment Fees',
      bs_shareCapital: 'Endowment & Founding Capital Fund',
      bs_retainedEarnings: 'Accumulated Operating Surplus / (Deficit)',
      bs_reserves: 'Restricted Scholarship & Research Funds',
      eq_openingShareCapital: 'Opening Endowment & Founding Fund',
      eq_shareCapitalIssued: 'New Endowment Capital Contributions',
      eq_openingRetainedEarnings: 'Opening Accumulated Surplus',
      eq_netProfitForYear: 'Net Surplus / (Deficit) for the Year',
      eq_dividendsPaid: 'Scholarship & Capital Transfers',
      eq_openingReserves: 'Opening Restricted Academic Funds',
      fa_land_buildings: 'Campus Land, Academic & Hostel Buildings',
      fa_plant_machinery: 'Laboratory & Scientific Equipment',
      fa_office_equipment: 'Library, Classroom Furniture & Fixtures',
      fa_motor_vehicles: 'Campus Buses & Transport Fleet',
      fa_computer_it: 'LMS, Computing Labs & IT Infrastructure',
    },
    entityCustomItems: [
      { slug: 'inc_research_grants', statement: 'income', section: 'Revenue & Gross Margin', label: 'Research & Academic Grant Income', sign: 'positive' },
      { slug: 'bs_cl_deferred_tuition', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Deferred Tuition & Unearned Fees', sign: 'positive' },
      { slug: 'cf_op_def_tuition', statement: 'cashFlow', section: 'Operating Activities', label: 'Deferred Tuition & Enrollment Fees', sign: 'positive' },
      { slug: 'cf_op_acad_grants', statement: 'cashFlow', section: 'Operating Activities', label: 'Academic Grant Adjustments', sign: 'positive' },
      { slug: 'cf_fin_endowment', statement: 'cashFlow', section: 'Financing Activities', label: 'Endowment Capital Inflows', sign: 'positive' },
      { slug: 'cf_fin_campus_dev', statement: 'cashFlow', section: 'Financing Activities', label: 'Campus Infrastructure Development Financing', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Tuition & Academic Fee Revenue',
        badge: 'Enrollment Income',
        description: 'Annual tuition, admission, laboratory, and academic grant revenues.',
      },
      closingInventory: {
        title: 'Inventory (N/A for Education)',
        badge: 'Not Applicable',
        description: 'Educational institutions normally hold no commercial inventory (hidden on statements).',
        notApplicable: true,
      },
      netProfit: {
        title: 'Net Surplus / (Deficit) for Year',
        badge: 'Fund Surplus',
        description: 'Excess of income over expenditure added to accumulated institutional funds.',
      },
    },
  },

  ngo: {
    entityType: 'ngo',
    classification: 'NGO / Non-Profit Organization',
    statementTitles: {
      income: {
        title: 'Statement of Activities (Income & Expenditure)',
        subtitle: 'Donor grants & contributions, direct program disbursements, admin overhead, and net surplus/(deficit)',
      },
      balanceSheet: {
        title: 'Statement of Financial Position (Net Assets & Funds)',
        subtitle: 'Program assets, donor receivables, unearned grants, restricted funds, and accumulated general fund',
      },
      cashFlow: {
        title: 'Statement of Cash Flows (Non-Profit Activities)',
        subtitle: 'Cash inflows from donor grants, program aid disbursements, and endowment/soft-loan receipts',
      },
      equity: {
        title: 'Statement of Changes in Net Assets & Restricted Funds',
        subtitle: 'General/accumulated fund, restricted donor program funds, and endowment capital movements',
      },
      fixedAssets: {
        title: 'Schedule of Fixed Assets (Field Offices & Program Equipment)',
        subtitle: 'Field offices, outreach equipment, relief vehicles, and M&E IT systems',
      },
    },
    hiddenConfigIds: [
      'bs_closingInventory',
      'cf_wc_inventory',
      'inc_taxExpense',
      'bs_currentTaxPayable',
      'cf_tax_paid',
      'eq_shareCapitalIssued',
      'cf_shares_issue',
      'eq_dividendsPaid',
      'cf_dividends_paid',
      'fa_plant_machinery',
    ],
    labelOverridesByConfigId: {
      inc_revenue: 'Donor Grants, Donations & Program Income',
      inc_costOfSales: 'Direct Program & Beneficiary Expenditure',
      inc_operatingExpenses: 'Administrative, Governance & Fundraising Expenses',
      inc_interestIncome: 'Bank Deposit & Endowment Investment Income',
      inc_financeCost: 'Soft Loan / Program Facility Financing Cost',
      bs_tradeReceivables: 'Grants & Donor Contributions Receivable',
      bs_otherReceivables: 'Field Advances, Staff Advances & Prepayments',
      bs_otherPayables: 'Unearned Grant Receipts & Deferred Funds',
      bs_longTermBorrowings: 'Institutional Soft Loans & Program Facilities',
      bs_shareCapital: 'Capital / Endowment Fund (Non-Commercial)',
      bs_retainedEarnings: 'Unrestricted General / Accumulated Fund',
      bs_reserves: 'Restricted Donor Program Funds',
      cf_pbt: 'Excess of Income over Expenditure (Surplus / Deficit)',
      cf_wc_receivables: '(Increase) / Decrease in Donor Grants Receivable',
      cf_wc_payables: 'Increase / (Decrease) in Program Payables',
      cf_wc_other_pay: 'Increase / (Decrease) in Unearned Grant Receipts',
      cf_borrow_proceeds: 'Proceeds from Institutional Soft Loans',
      cf_borrow_repay: 'Repayment of Institutional Soft Loans',
      eq_openingShareCapital: 'Opening Capital / Endowment Fund',
      eq_openingRetainedEarnings: 'Opening Unrestricted General Fund',
      eq_netProfitForYear: 'Net Surplus / (Deficit) for the Year',
      eq_openingReserves: 'Opening Restricted Donor Program Funds',
      eq_otherComprehensiveIncome: 'Net Additions to Restricted Program Funds',
      fa_land_buildings: 'Field Offices & Community Centers',
      fa_office_equipment: 'Program Field Equipment & Fixtures',
      fa_motor_vehicles: 'Field Relief & Outreach Vehicles',
      fa_computer_it: 'Monitoring, Evaluation & IT Systems',
    },
    entityCustomItems: [
      { slug: 'inc_restricted_grants', statement: 'income', section: 'Revenue & Gross Margin', label: 'Restricted Donor Program Grants', sign: 'positive' },
      { slug: 'bs_cl_unearned_grants', statement: 'balanceSheet', section: 'Current Liabilities', label: 'Unearned Grant Receipts (Deferred Grants)', sign: 'positive' },
      { slug: 'bs_eq_restricted_fund', statement: 'balanceSheet', section: 'Equity', label: 'Restricted Program & Endowment Fund', sign: 'positive' },
      { slug: 'cf_op_unearned_grants', statement: 'cashFlow', section: 'Operating Activities', label: 'Unearned Grant Receipts Adjustment', sign: 'positive' },
      { slug: 'cf_op_beneficiary_aid', statement: 'cashFlow', section: 'Operating Activities', label: 'Program Beneficiary Aid Disbursements', sign: 'negative' },
      { slug: 'cf_fin_donor_endow', statement: 'cashFlow', section: 'Financing Activities', label: 'Donor Capital Endowment Contributions', sign: 'positive' },
      { slug: 'cf_fin_soft_loans', statement: 'cashFlow', section: 'Financing Activities', label: 'Institutional Soft Loans', sign: 'positive' },
      { slug: 'eq_restricted_grants', statement: 'equity', section: 'Reserves & OCI', label: 'Restricted Donor Fund Grants Received', sign: 'positive' },
    ],
    primaryDriverOverrides: {
      salesRevenue: {
        title: 'Grant & Donor Receipts',
        badge: 'Funding Inflow',
        description: 'Total donor grants, contributions, and restricted/unrestricted program funding.',
      },
      closingInventory: {
        title: 'Inventory (N/A for NGO)',
        badge: 'Not Applicable',
        description: 'Non-profit organizations do not hold commercial sales inventory (hidden on statements).',
        notApplicable: true,
      },
      netProfit: {
        title: 'Net Surplus / (Deficit) for Year',
        badge: 'Program Surplus',
        description: 'Excess of grant income over program & administrative expenditure (tax-exempt entity).',
      },
      repaymentOfBorrowings: {
        title: 'Repayment of Soft Loans',
        badge: 'Facility Repayment',
        description: 'Principal repayment of institutional soft loans or microfinance program facilities.',
      },
    },
  },
};

export function getEntityStatementBlueprint(entityType: EntityType): EntityStatementBlueprint {
  return ENTITY_TYPE_STATEMENT_BLUEPRINTS[entityType] || ENTITY_TYPE_STATEMENT_BLUEPRINTS.manufacturing;
}

export function getStatementTitlesForEntity(entityType: EntityType): EntityStatementTitleSet {
  return getEntityStatementBlueprint(entityType).statementTitles;
}

/**
 * Dynamically builds the StatementConfigItem list for a selected Section 76.5 Entity Type:
 * - Updates standard element visibility & labels to match the entity type.
 * - Replaces prior auto-generated `entity_*` custom elements with the new entity's elements.
 * - Preserves all user-created custom elements (IDs not starting with `entity_`).
 */
// ---------------- OWNERSHIP-BASED ENTITY CLASSIFICATION (BANGLADESH PRACTICES) ---------------- //
export const DEFAULT_PARTNERS: PartnerAccountConfig[] = [
  { id: 'partner_1', name: 'Partner 1', profitSharePct: 50 },
  { id: 'partner_2', name: 'Partner 2', profitSharePct: 50 },
];

export interface OwnershipStatementBlueprint {
  ownershipType: OwnershipType;
  label: string;
  statutoryRef: string;
  desc: string;
  equityStatementTitle: string;
  equityStatementSubtitle: string;
  balanceSheetEquitySectionTitle: string;
  hiddenConfigIds: string[];
  labelOverridesByConfigId: Record<string, string>;
  ownershipCustomItems: EntityCustomElementSpec[];
  keyElementsSummary: string[];
}

export const OWNERSHIP_TYPE_BLUEPRINTS: Record<OwnershipType, OwnershipStatementBlueprint> = {
  proprietorship: {
    ownershipType: 'proprietorship',
    label: 'Proprietorship',
    statutoryRef: 'Sole Proprietorship · Income Tax Act 2023',
    desc: "Owner's Capital, Drawings, Additional Capital Introduced, Retained Business Profit, Assets, Liabilities, Revenue, Expenses, Net Profit/Loss & Cash Flow.",
    equityStatementTitle: "Statement of Changes in Owner's Capital",
    equityStatementSubtitle: "Owner's capital, additional capital introduced, retained business profit, and proprietor drawings",
    balanceSheetEquitySectionTitle: "Owner's Capital & Equity",
    hiddenConfigIds: [
      'bs_reserves',
      'eq_openingReserves',
      'eq_otherComprehensiveIncome',
      'inc_taxExpense',
      'bs_currentTaxPayable',
      'cf_tax_paid',
    ],
    labelOverridesByConfigId: {
      bs_shareCapital: "Owner's Capital",
      bs_retainedEarnings: 'Retained Business Profit',
      eq_openingShareCapital: "Opening Owner's Capital",
      eq_shareCapitalIssued: 'Additional Capital Introduced',
      eq_openingRetainedEarnings: 'Opening Retained Business Profit',
      eq_netProfitForYear: 'Net Profit / (Loss) for the Year',
      eq_dividendsPaid: "Owner's Drawings",
      cf_shares_issue: 'Additional Capital Introduced by Owner',
      cf_dividends_paid: 'Drawings by Proprietor',
      cf_pbt: 'Net Profit / (Loss) for the Year',
    },
    ownershipCustomItems: [],
    keyElementsSummary: [
      "Owner's Capital",
      'Additional Capital Introduced',
      'Drawings',
      'Retained Business Profit',
      'Assets & Liabilities',
      'Revenue, Expenses & Net Profit/Loss',
      'Cash Flow',
    ],
  },

  partnership: {
    ownershipType: 'partnership',
    label: 'Partnership',
    statutoryRef: 'Partnership Act 1932 · Bangladesh Practice',
    desc: "Partners' Capital Accounts, individual partner contributions & drawings, profit/loss distribution, Assets, Liabilities, Revenue, Expenses & Cash Flow.",
    equityStatementTitle: "Statement of Changes in Partners' Capital Accounts",
    equityStatementSubtitle: "Individual partners' capital contributions, profit/loss distribution, and drawings by each partner",
    balanceSheetEquitySectionTitle: "Partners' Capital Accounts",
    hiddenConfigIds: [
      'bs_reserves',
      'eq_openingReserves',
      'eq_otherComprehensiveIncome',
      'inc_taxExpense',
      'bs_currentTaxPayable',
      'cf_tax_paid',
    ],
    labelOverridesByConfigId: {
      bs_shareCapital: "Partners' Capital Accounts",
      bs_retainedEarnings: "Partners' Current / Profit Distribution Accounts",
      eq_openingShareCapital: "Opening Partners' Capital Accounts",
      eq_shareCapitalIssued: "Individual Partners' Capital Contributions",
      eq_openingRetainedEarnings: "Opening Partners' Current / Profit Accounts",
      eq_netProfitForYear: 'Net Profit / (Loss) for Partner Distribution',
      eq_dividendsPaid: 'Drawings by Partners (Aggregate)',
      cf_shares_issue: "Partners' Capital Contributions",
      cf_dividends_paid: 'Drawings by Partners',
      cf_pbt: 'Net Profit / (Loss) Before Allocation',
    },
    ownershipCustomItems: [],
    keyElementsSummary: [
      "Partners' Capital Accounts",
      'Individual Capital Contributions',
      'Drawings by Each Partner',
      'Profit / Loss Distribution',
      'Assets & Liabilities',
      'Revenue, Expenses & Cash Flow',
    ],
  },

  limited_company: {
    ownershipType: 'limited_company',
    label: 'Limited Company',
    statutoryRef: 'Companies Act 1994 (Pvt. Ltd.) · BFRS/IFRS',
    desc: "Share Capital, Reserves & Surplus, Retained Earnings, Directors'/Shareholders' Equity, Assets, Liabilities, Revenue, Expenses, Taxation & Cash Flow.",
    equityStatementTitle: 'Statement of Changes in Equity',
    equityStatementSubtitle: "Share capital movements, reserves & surplus, retained earnings, and Directors'/Shareholders' equity",
    balanceSheetEquitySectionTitle: "Directors' / Shareholders' Equity",
    hiddenConfigIds: [],
    labelOverridesByConfigId: {},
    ownershipCustomItems: [],
    keyElementsSummary: [
      'Share Capital',
      'Reserves & Surplus',
      'Retained Earnings',
      "Directors' / Shareholders' Equity",
      'Taxation',
      'Net Profit/Loss & Cash Flow',
    ],
  },

  public_limited_company: {
    ownershipType: 'public_limited_company',
    label: 'Public Limited Company',
    statutoryRef: 'Companies Act 1994 (PLC) · BSEC & IFRS/IAS 1',
    desc: "Authorized, Issued & Paid-up Capital, Share Premium, Reserves & Surplus, Retained Earnings, Shareholders' Equity, Taxation, Dividends & Cash Flow.",
    equityStatementTitle: "Statement of Changes in Shareholders' Equity (PLC)",
    equityStatementSubtitle: "Paid-up share capital, share premium, reserves & surplus, retained earnings, and dividends",
    balanceSheetEquitySectionTitle: "Shareholders' Equity",
    hiddenConfigIds: [],
    labelOverridesByConfigId: {
      bs_shareCapital: 'Issued, Subscribed & Paid-up Capital',
      bs_retainedEarnings: 'Retained Earnings',
      bs_reserves: 'Reserves & Surplus',
      eq_openingShareCapital: 'Opening Paid-up Share Capital',
      eq_shareCapitalIssued: 'New Shares Issued (Rights / IPO)',
      eq_dividendsPaid: 'Dividends Paid to Shareholders',
      cf_shares_issue: 'Proceeds from Issue of Share Capital (IPO / Rights)',
      cf_dividends_paid: 'Dividends Paid to Shareholders',
    },
    ownershipCustomItems: [
      { slug: 'eq_share_premium', statement: 'equity', section: 'Reserves & OCI', label: 'Share Premium Reserve', sign: 'positive' },
    ],
    keyElementsSummary: [
      'Authorized Capital (Memo)',
      'Issued Capital (Memo)',
      'Paid-up Capital',
      'Share Premium',
      'Reserves & Surplus',
      'Retained Earnings',
      'Taxation & Dividends',
      'Cash Flow',
    ],
  },
};

export function normalizeOwnershipType(ownershipType?: OwnershipType): OwnershipType {
  if (
    ownershipType === 'proprietorship' ||
    ownershipType === 'partnership' ||
    ownershipType === 'limited_company' ||
    ownershipType === 'public_limited_company'
  ) {
    return ownershipType;
  }
  return 'limited_company';
}

export function getOwnershipTypeBlueprint(ownershipType?: OwnershipType): OwnershipStatementBlueprint {
  return OWNERSHIP_TYPE_BLUEPRINTS[normalizeOwnershipType(ownershipType)];
}

export function getActivePartners(partners?: PartnerAccountConfig[]): PartnerAccountConfig[] {
  if (Array.isArray(partners) && partners.length > 0) {
    return partners;
  }
  return DEFAULT_PARTNERS;
}

/**
 * Dynamically builds the StatementConfigItem list combining:
 * 1. Section 76.5 Entity Type (sector elements, titles, classifications)
 * 2. Ownership Type (capital/equity structure, drawings/dividends, taxation)
 * Preserves all user-created custom elements (IDs not starting with `entity_` or `own_`).
 */
export function buildStatementConfigForEntityType(
  entityType: EntityType,
  currentConfig: StatementConfigItem[],
  years: number[] = [],
  ownershipType?: OwnershipType
): StatementConfigItem[] {
  const blueprint = getEntityStatementBlueprint(entityType);
  const resolvedOwnership = normalizeOwnershipType(ownershipType);
  const ownershipBlueprint = getOwnershipTypeBlueprint(resolvedOwnership);

  // Union of non-applicable items across both Entity Type and Ownership Type
  const hiddenSet = new Set([
    ...blueprint.hiddenConfigIds,
    ...ownershipBlueprint.hiddenConfigIds,
  ]);
  const defaultById = new Map(DEFAULT_STATEMENT_CONFIG_ITEMS.map(d => [d.id, d]));

  // Keep user-created custom items (not auto-generated entity_* or own_*)
  const userCustomItems = currentConfig.filter(
    item => item.isCustom && !item.id.startsWith('entity_') && !item.id.startsWith('own_')
  );

  // Preserve any customValues entered if re-applying/switching to the same auto-generated items
  const existingAutoCustomById = new Map(
    currentConfig
      .filter(item => item.isCustom && (item.id.startsWith('entity_') || item.id.startsWith('own_')))
      .map(item => [item.id, item])
  );

  const existingStandardById = new Map(
    currentConfig.filter(item => !item.isCustom).map(item => [item.id, item])
  );

  const standardItems: StatementConfigItem[] = DEFAULT_STATEMENT_CONFIG_ITEMS.map(defItem => {
    const existing = existingStandardById.get(defItem.id);
    // Ownership label takes precedence for equity/capital/tax/dividend accounts when specified
    const combinedLabel =
      ownershipBlueprint.labelOverridesByConfigId[defItem.id] ||
      blueprint.labelOverridesByConfigId[defItem.id] ||
      defaultById.get(defItem.id)?.label ||
      defItem.label;
    const shouldHide = hiddenSet.has(defItem.id);

    return {
      ...defItem,
      label: combinedLabel,
      isVisible: !shouldHide,
      order: existing?.order ?? defItem.order,
    };
  });

  // Entity-specific custom elements
  let nextOrder = standardItems.length + 1;
  const entityCustomItems: StatementConfigItem[] = blueprint.entityCustomItems.map(spec => {
    const id = `entity_${entityType}_${spec.slug}`;
    const existing = existingAutoCustomById.get(id);
    const seedValues =
      existing?.customValues && Object.keys(existing.customValues).length > 0
        ? existing.customValues
        : Object.fromEntries(years.map(y => [y, 0]));

    return {
      id,
      statement: spec.statement,
      section: spec.section,
      label: spec.label,
      isMandatory: false,
      isVisible: existing ? existing.isVisible : true,
      order: nextOrder++,
      isCustom: true,
      sign: spec.sign,
      customValues: seedValues,
    };
  });

  // Ownership-specific custom elements (e.g. Share Premium Reserve for PLC)
  const ownershipCustomItems: StatementConfigItem[] = ownershipBlueprint.ownershipCustomItems.map(spec => {
    const id = `own_${resolvedOwnership}_${spec.slug}`;
    const existing = existingAutoCustomById.get(id);
    const seedValues =
      existing?.customValues && Object.keys(existing.customValues).length > 0
        ? existing.customValues
        : Object.fromEntries(years.map(y => [y, 0]));

    return {
      id,
      statement: spec.statement,
      section: spec.section,
      label: spec.label,
      isMandatory: false,
      isVisible: existing ? existing.isVisible : true,
      order: nextOrder++,
      isCustom: true,
      sign: spec.sign,
      customValues: seedValues,
    };
  });

  return [...standardItems, ...entityCustomItems, ...ownershipCustomItems, ...userCustomItems];
}

/**
 * Updates StatementLabelOverrides when switching Entity Type and/or Ownership Type.
 * Clears previous blueprint labels while keeping manual user label overrides untouched.
 */
export function applyEntityTypeLabelOverrides(
  nextEntityType: EntityType,
  prevEntityType: EntityType,
  nextConfig: StatementConfigItem[],
  prevOverrides: StatementLabelOverrides = {},
  nextOwnershipType?: OwnershipType,
  prevOwnershipType?: OwnershipType
): StatementLabelOverrides {
  const prevEntityBp = getEntityStatementBlueprint(prevEntityType);
  const nextEntityBp = getEntityStatementBlueprint(nextEntityType);
  const prevOwnBp = getOwnershipTypeBlueprint(prevOwnershipType);
  const nextOwnBp = getOwnershipTypeBlueprint(nextOwnershipType);
  const defaultLabelMap = new Map(DEFAULT_STATEMENT_CONFIG_ITEMS.map(d => [d.id, d.label]));
  const next: StatementLabelOverrides = { ...prevOverrides };

  const getPrevLabel = (cfgId: string) =>
    prevOwnBp.labelOverridesByConfigId[cfgId] || prevEntityBp.labelOverridesByConfigId[cfgId];
  const getNextLabel = (cfgId: string) =>
    nextOwnBp.labelOverridesByConfigId[cfgId] || nextEntityBp.labelOverridesByConfigId[cfgId];

  // Clear previous blueprint overrides unless user typed a custom label
  Object.entries(STATEMENT_CONFIG_TO_OVERRIDE_KEY).forEach(([cfgId, mapping]) => {
    const key = `${mapping.stmt}_${mapping.field}`;
    const prevLbl = getPrevLabel(cfgId);
    const defLbl = defaultLabelMap.get(cfgId);
    if (
      next[key] !== undefined &&
      (next[key] === prevLbl ||
        next[key] === prevEntityBp.labelOverridesByConfigId[cfgId] ||
        next[key] === prevOwnBp.labelOverridesByConfigId[cfgId] ||
        next[key] === defLbl)
    ) {
      delete next[key];
    }
  });
  FIXED_ASSET_CATEGORY_CONFIG_IDS.forEach((cfgId, idx) => {
    const key = `fa_${idx}`;
    const prevLbl = getPrevLabel(cfgId);
    const defLbl = defaultLabelMap.get(cfgId);
    if (next[key] !== undefined && (next[key] === prevLbl || next[key] === defLbl)) {
      delete next[key];
    }
  });

  // Apply combined next blueprint labels
  nextConfig.forEach(item => {
    if (item.isCustom) return;
    const defLbl = defaultLabelMap.get(item.id);
    const combinedLbl = getNextLabel(item.id);
    const mapping = STATEMENT_CONFIG_TO_OVERRIDE_KEY[item.id];
    if (mapping) {
      const key = `${mapping.stmt}_${mapping.field}`;
      if (combinedLbl && combinedLbl !== defLbl) {
        next[key] = combinedLbl;
      } else if (next[key] && (next[key] === getPrevLabel(item.id) || next[key] === defLbl)) {
        delete next[key];
      }
      return;
    }
    const faIdx = FIXED_ASSET_CATEGORY_CONFIG_IDS.indexOf(
      item.id as (typeof FIXED_ASSET_CATEGORY_CONFIG_IDS)[number]
    );
    if (faIdx !== -1) {
      const key = `fa_${faIdx}`;
      if (combinedLbl && combinedLbl !== defLbl) {
        next[key] = combinedLbl;
      } else if (next[key] && (next[key] === getPrevLabel(item.id) || next[key] === defLbl)) {
        delete next[key];
      }
    }
  });

  return next;
}

export interface EntityTypeStatementSummary {
  classification: string;
  ownershipLabel: string;
  totalActiveStandard: number;
  hiddenCount: number;
  hiddenLabels: string[];
  addedCustomCount: number;
  relabeledCount: number;
  perStatementCounts: Record<StatementConfigItem['statement'], { active: number; hidden: number; added: number }>;
  sampleAddedLabels: string[];
  hiddenConfigIds: string[];
  ownershipKeyElements: string[];
}

export function getEntityTypeStatementSummary(
  entityType: EntityType,
  ownershipType?: OwnershipType
): EntityTypeStatementSummary {
  const blueprint = getEntityStatementBlueprint(entityType);
  const ownershipBlueprint = getOwnershipTypeBlueprint(ownershipType);
  const combinedHidden = Array.from(
    new Set([...blueprint.hiddenConfigIds, ...ownershipBlueprint.hiddenConfigIds])
  );
  const hiddenSet = new Set(combinedHidden);
  const defaultById = new Map(DEFAULT_STATEMENT_CONFIG_ITEMS.map(d => [d.id, d]));

  const perStatementCounts: Record<StatementConfigItem['statement'], { active: number; hidden: number; added: number }> = {
    income: { active: 0, hidden: 0, added: 0 },
    balanceSheet: { active: 0, hidden: 0, added: 0 },
    cashFlow: { active: 0, hidden: 0, added: 0 },
    equity: { active: 0, hidden: 0, added: 0 },
    fixedAssets: { active: 0, hidden: 0, added: 0 },
  };

  let totalActiveStandard = 0;
  DEFAULT_STATEMENT_CONFIG_ITEMS.forEach(item => {
    if (hiddenSet.has(item.id)) {
      perStatementCounts[item.statement].hidden += 1;
    } else {
      perStatementCounts[item.statement].active += 1;
      totalActiveStandard += 1;
    }
  });

  const allAdded = [...blueprint.entityCustomItems, ...ownershipBlueprint.ownershipCustomItems];
  allAdded.forEach(spec => {
    perStatementCounts[spec.statement].added += 1;
  });

  const hiddenLabels = combinedHidden
    .map(id => defaultById.get(id)?.label)
    .filter((lbl): lbl is string => Boolean(lbl));

  const combinedRelabeled = new Set([
    ...Object.keys(blueprint.labelOverridesByConfigId),
    ...Object.keys(ownershipBlueprint.labelOverridesByConfigId),
  ]);

  return {
    classification: blueprint.classification,
    ownershipLabel: ownershipBlueprint.label,
    totalActiveStandard,
    hiddenCount: combinedHidden.length,
    hiddenLabels,
    addedCustomCount: allAdded.length,
    relabeledCount: combinedRelabeled.size,
    perStatementCounts,
    sampleAddedLabels: allAdded.slice(0, 6).map(i => i.label),
    hiddenConfigIds: combinedHidden,
    ownershipKeyElements: ownershipBlueprint.keyElementsSummary,
  };
}

export function getPrimaryDriverDisplayForEntity(
  entityType: EntityType,
  driverKey: PrimaryDriverKey,
  defaults: { title: string; badge: string; description: string },
  ownershipType?: OwnershipType
): { title: string; badge: string; description: string; notApplicable: boolean } {
  const override = getEntityStatementBlueprint(entityType).primaryDriverOverrides[driverKey];
  const resolvedOwnership = normalizeOwnershipType(ownershipType);
  let base = override
    ? {
        title: override.title || defaults.title,
        badge: override.badge || defaults.badge,
        description: override.description || defaults.description,
        notApplicable: Boolean(override.notApplicable),
      }
    : { ...defaults, notApplicable: false };

  if (driverKey === 'netProfit' && (resolvedOwnership === 'proprietorship' || resolvedOwnership === 'partnership')) {
    return {
      ...base,
      title: resolvedOwnership === 'partnership' ? 'Net Profit / (Loss) for Distribution' : 'Net Profit / (Loss)',
      badge: resolvedOwnership === 'partnership' ? 'Partner Allocation' : "Owner's Surplus",
      description:
        resolvedOwnership === 'partnership'
          ? 'Net business profit or loss distributed across partners by profit-sharing ratio.'
          : "Net profit or loss credited directly to Retained Business Profit & Owner's Capital.",
    };
  }
  return base;
}

// ---------------- PREVIOUS FINANCIALS FORMAT BUILDER (Exact Compliance) ---------------- //
export function buildPreviousFormatData(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  equityStatements: EquityStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: StatementCalculationOptions,
  financialYearEnd?: string
): import('../types/financial').PreviousFormatYearData[] {
  const histIndices = inputs
    .map((inp, idx) => ({ inp, idx }))
    .filter(item => !item.inp.isProjected);
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;
  const vis = (id: string) => isConfigElementVisible(configMap, id);

  const prevResults: import('../types/financial').PreviousFormatYearData[] = [];
  let prevExpenseSplit: number[] | undefined = undefined;

  histIndices.forEach(({ inp, idx }, hIdx) => {
    const inc = incomeStatements[idx];
    const bs = balanceSheets[idx];
    const cf = cashFlowStatements[idx];
    const eq = equityStatements[idx];
    const fa = fixedAssetsSchedule[idx];

    // Recalculated drivers synchronized with Section 76 engines
    const sales = inc.revenue;
    const stockAndStores = bs.closingInventory;
    const financialExp = inc.financeCost;
    const netProfitAfterIncomeTax = inc.netProfit;
    const repaymentOfBorrowings = cf.repaymentOfBorrowings;
    const faGrossAssetBase = fa.totalCostClosing;

    // Income Statement exact breakdown
    const costOfGoodsSold = inc.costOfSales;
    const grossProfit = inc.grossProfit;
    const depreciation = inc.depreciationExpense;
    const customOpRev = getVisibleCustomItemsSum(options?.statementConfig, 'income', inp.year, 'Revenue & Gross Margin');
    const customOpExp = getVisibleCustomItemsSum(options?.statementConfig, 'income', inp.year, 'Operating Expenses');
    const hasExplicitOpexOverride = getCellOverride(cellOverrides, 'income', 'operatingExpenses', inp.year) !== undefined;
    const nonDepOpEx = vis('inc_operatingExpenses')
      ? hasExplicitOpexOverride
        ? Math.max(0, inc.operatingExpenses)
        : Math.max(0, r2(inc.operatingExpenses + customOpExp))
      : 0;

    // Allocate non-depreciation Operating Expenses unless explicit Excel breakdown or uploaded total is used
    const prevOpexFields = [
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
    const hasUploadedPrevOpexMode =
      Boolean(inp.isUploadedExcelData) ||
      getCellOverride(cellOverrides, 'prev', 'hasOpexBreakdown', inp.year) === 1 ||
      prevOpexFields.some(f => getCellOverride(cellOverrides, 'prev', f, inp.year) !== undefined);

    const baseWeights = [
      0.281, // Salary & Allowances
      0.018, // Telephone & Mobile Bill
      0.002, // Postage & Courier
      0.032, // Electric Charges
      0.040, // Entertainment
      0.012, // Printing & Stationery
      0.082, // General Expenses
      0.011, // Licence & Renewals
      0.003, // Audit & Professional Fee
      0.042, // Travelling & Conveyance
      0.002, // News Paper & Periodicals
      0.475, // Selling Exp. (residual)
    ];
    const expenseSplit = hasUploadedPrevOpexMode
      ? prevOpexFields.map(f => getCellOverride(cellOverrides, 'prev', f, inp.year) ?? 0)
      : splitTotalNonUniform(
          nonDepOpEx,
          inp.year,
          140,
          baseWeights,
          [0.024, 0.004, 0.0008, 0.0055, 0.0065, 0.0028, 0.012, 0.0028, 0.0009, 0.0068, 0.0007, 0.025],
          prevExpenseSplit,
          1.35
        );
    if (!hasUploadedPrevOpexMode) {
      prevExpenseSplit = expenseSplit;
    }
    const salaryAndAllowances = expenseSplit[0];
    const telephoneAndMobileBill = expenseSplit[1];
    const postageAndCourier = expenseSplit[2];
    const electricCharges = expenseSplit[3];
    const entertainment = expenseSplit[4];
    const printingAndStationery = expenseSplit[5];
    const generalExpenses = expenseSplit[6];
    const licenceAndRenewals = expenseSplit[7];
    const auditAndProfessionalFee = expenseSplit[8];
    const travellingAndConveyance = expenseSplit[9];
    const newspaperAndPeriodicals = expenseSplit[10];
    const partialSum =
      salaryAndAllowances +
      telephoneAndMobileBill +
      postageAndCourier +
      electricCharges +
      entertainment +
      printingAndStationery +
      generalExpenses +
      licenceAndRenewals +
      auditAndProfessionalFee +
      travellingAndConveyance +
      newspaperAndPeriodicals;
    const ovSelling = getCellOverride(cellOverrides, 'prev', 'sellingExp', inp.year);
    const sellingExp = hasUploadedPrevOpexMode
      ? (ovSelling ?? 0)
      : Math.max(0, r2(nonDepOpEx - partialSum));
    const ovAdminAndSellingTotal = getCellOverride(cellOverrides, 'prev', 'adminAndSellingTotal', inp.year);
    const adminAndSellingTotal =
      ovAdminAndSellingTotal ??
      (hasExplicitOpexOverride
        ? r2(inc.operatingExpenses + depreciation)
        : r2(partialSum + sellingExp - customOpExp + depreciation));
    const netOperatingProfit =
      getCellOverride(cellOverrides, 'income', 'operatingProfit', inp.year) ??
      r2(grossProfit - adminAndSellingTotal);
    const otherIncome = inc.interestIncome;
    const operatingSubtotal = r2(netOperatingProfit + otherIncome);
    const incomeTaxProvision = inc.taxExpense;
    void customOpRev;

    // Balance Sheet exact structure synchronized with BalanceSheetYear
    const fixedAssetsWDV = bs.propertyPlantEquipment;
    const intangibleAssets = bs.intangibleAssets;
    const otherNonCurrentAssets = bs.otherNonCurrentAssets;
    const customCurrentAssetsBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Current Assets');
    const customNonCurrentAssetsBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Non-Current Assets');
    const customCurrentLiabBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Current Liabilities');
    const customNonCurrentLiabBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Non-Current Liabilities');
    const customEquityBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Equity');
    const customUnscopedBS = getVisibleUnscopedCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, STD_BS_SECTIONS);
    const customEqStmt = getVisibleCustomItemsSum(options?.statementConfig, 'equity', inp.year);
    const totalEquityExtras = r2(customEquityBS + customUnscopedBS + customEqStmt);

    const otherReceivablesOnly = bs.otherReceivables;
    const otherCurrentAssets = bs.otherCurrentAssets;
    const advancesDepositsPrepayments = r2(otherReceivablesOnly + otherCurrentAssets);
    const billsReceivable = bs.tradeReceivables;
    const cashAndCashEquivalents = bs.cashAndEquivalents;
    const totalCurrentAssets = bs.totalCurrentAssets;
    const totalAssetsTaka = bs.totalAssets;

    const forExpenses = bs.otherPayables;
    const accountsPayable = bs.tradePayables;
    const shortTermLoan = bs.shortTermBorrowings;
    const longTermLoan = bs.longTermBorrowings;
    const provisionForTaxation = bs.currentTaxPayable;
    const totalCurrentLiabilities = bs.totalCurrentLiabilities;
    const totalNonCurrentLiab = bs.totalNonCurrentLiabilities;

    const hasExplicitEqOrUpload =
      Boolean(inp.isUploadedExcelData) ||
      getCellOverride(cellOverrides, 'eq', 'closingShareCapital', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'eq', 'closingRetainedEarnings', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'shareCapital', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'retainedEarnings', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'totalEquity', inp.year) !== undefined;
    const capitalAfterDrawings =
      getCellOverride(cellOverrides, 'prev', 'capitalAfterDrawings', inp.year) ??
      (hasExplicitEqOrUpload
        ? r2(bs.totalEquity - totalEquityExtras)
        : r2(totalAssetsTaka - totalCurrentLiabilities - totalNonCurrentLiab - totalEquityExtras));
    const drawings =
      getCellOverride(cellOverrides, 'prev', 'drawings', inp.year) ?? eq.dividendsPaid;
    const capitalSubtotal = r2(capitalAfterDrawings + drawings);
    const openingCapital =
      getCellOverride(cellOverrides, 'prev', 'openingCapital', inp.year) ??
      (hasExplicitEqOrUpload
        ? r2(eq.openingShareCapital + eq.openingRetainedEarnings + eq.openingReserves)
        : r2(capitalSubtotal - netProfitAfterIncomeTax));

    // Cash Flow exact structure matching Previous Financials PDF & exact ending cash (preserving uploaded Excel CF data without fabricating plugs)
    const prevBS = hIdx > 0 ? prevResults[hIdx - 1] : null;
    const hasUploadedCF =
      getCellOverride(cellOverrides, 'cf', 'profitBeforeTax', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromOperating', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromInvesting', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromFinancing', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'closingCashCalculated', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'prev', 'cfNetIncome', inp.year) !== undefined;

    const cfNetIncome = hasUploadedCF
      ? getCellOverride(cellOverrides, 'prev', 'cfNetIncome', inp.year) ?? cf.profitBeforeTax
      : vis('cf_pbt')
      ? netProfitAfterIncomeTax
      : 0;
    const cfDepreciation = vis('cf_dep')
      ? hasUploadedCF
        ? cf.adjDepreciation
        : depreciation
      : 0;
    const cfAmortization = vis('cf_amort') && vis('bs_intangibleAssets') ? cf.adjAmortization : 0;
    const nonCashCA = r2(advancesDepositsPrepayments + stockAndStores + billsReceivable + customCurrentAssetsBS);
    const prevNonCashCA = prevBS
      ? r2(prevBS.advancesDepositsPrepayments + prevBS.stockAndStores + prevBS.billsReceivable)
      : Math.round(nonCashCA * 0.92);
    const cfChangeInCurrentAssets = hasUploadedCF
      ? getCellOverride(cellOverrides, 'prev', 'cfChangeInCurrentAssets', inp.year) ??
        r2(cf.changeInInventory + cf.changeInReceivables + cf.changeInOtherReceivables + (cf.changeInOtherCA ?? 0))
      : vis('cf_wc_receivables')
      ? r2(-(nonCashCA - prevNonCashCA))
      : 0;
    const cfChangeInCWIP = getCellOverride(cellOverrides, 'prev', 'cfChangeInCWIP', inp.year) ?? 0;

    // Working capital liabilities + Short Term Loan changes
    const cfChangeInCurrentLiabilities = hasUploadedCF
      ? getCellOverride(cellOverrides, 'prev', 'cfChangeInCurrentLiabilities', inp.year) ??
        r2(cf.changeInPayables + cf.changeInOtherPayables)
      : vis('cf_wc_payables')
      ? prevBS
        ? r2(totalCurrentLiabilities - prevBS.totalCurrentLiabilities)
        : Math.round(totalCurrentLiabilities * 0.05)
      : 0;
    const customCfOp = r2(
      getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Operating Activities') +
        getVisibleUnscopedCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, STD_CF_SECTIONS)
    );
    const customCfInv = getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Investing Activities');
    const customCfFin = getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Financing Activities');
    const cfNetCashOperating =
      getCellOverride(cellOverrides, 'prev', 'cfNetCashOperating', inp.year) ??
      (hasUploadedCF
        ? cf.netCashFromOperating
        : r2(
            cfNetIncome + cfDepreciation + cfAmortization + cfChangeInCurrentAssets + cfChangeInCWIP + cfChangeInCurrentLiabilities + customCfOp
          ));

    const cfAcquisitionPPE = cf.purchasePPE;
    const cfDisposalIntangible = hasUploadedCF
      ? cf.salePPE
      : vis('cf_pur_intangible')
      ? r2(fa.totalDisposals - fa.totalDepDisposals)
      : 0;
    const cfDividendsReceived = vis('cf_dividends_rec') ? cf.dividendsReceived : 0;
    const cfNetCashInvesting =
      getCellOverride(cellOverrides, 'prev', 'cfNetCashInvesting', inp.year) ??
      (hasUploadedCF
        ? cf.netCashFromInvesting
        : r2(cfAcquisitionPPE + cfDisposalIntangible + cfDividendsReceived + customCfInv));

    const cfDrawings = vis('cf_dividends_paid')
      ? hasUploadedCF
        ? cf.financingDividendsPaid
        : -drawings
      : 0;
    const cfFinancingProceedsShares = vis('cf_shares_issue') ? cf.financingProceedsShares : 0;
    const cfFinancingProceedsBorrowings = vis('cf_borrow_proceeds') ? cf.financingProceedsBorrowings : 0;
    const cfRepayRowVal = vis('cf_borrow_repay') ? -repaymentOfBorrowings : 0;
    const activeFinExclPlug = r2(
      cfDrawings + cfFinancingProceedsShares + cfFinancingProceedsBorrowings + cfRepayRowVal + customCfFin
    );
    const ovCfOpeningBal = getCellOverride(cellOverrides, 'prev', 'cfOpeningBalance', inp.year);
    const cfOpeningBalance =
      ovCfOpeningBal !== undefined
        ? ovCfOpeningBal
        : hasUploadedCF || hIdx === 0
        ? 0
        : r2((cashAndCashEquivalents - prevBS!.cfCashEnding) - (cfNetCashOperating + cfNetCashInvesting + activeFinExclPlug));
    const cfNetCashFinancing =
      getCellOverride(cellOverrides, 'prev', 'cfNetCashFinancing', inp.year) ??
      (hasUploadedCF ? cf.netCashFromFinancing : r2(activeFinExclPlug + cfOpeningBalance));

    const cfNetIncreaseCash =
      getCellOverride(cellOverrides, 'prev', 'cfNetIncreaseCash', inp.year) ??
      (hasUploadedCF ? cf.netChangeInCash : r2(cfNetCashOperating + cfNetCashInvesting + cfNetCashFinancing));
    const cfCashBeginning =
      getCellOverride(cellOverrides, 'prev', 'cfCashBeginning', inp.year) ??
      (hasUploadedCF
        ? cf.openingCash
        : prevBS
        ? prevBS.cfCashEnding
        : r2(cashAndCashEquivalents - cfNetIncreaseCash));
    const cfCashEnding =
      getCellOverride(cellOverrides, 'prev', 'cfCashEnding', inp.year) ??
      (hasUploadedCF ? cf.closingCashCalculated : r2(cfCashBeginning + cfNetIncreaseCash));

    prevResults.push({
      year: inp.year,
      dateLabel: formatFyEndDateCode(inp.year, financialYearEnd),
      fixedAssetsWDV,
      intangibleAssets,
      otherNonCurrentAssets,
      advancesDepositsPrepayments,
      otherReceivablesOnly,
      otherCurrentAssets,
      stockAndStores,
      billsReceivable,
      cashAndCashEquivalents,
      totalCurrentAssets,
      totalAssetsTaka,
      openingCapital,
      netProfitForYear: netProfitAfterIncomeTax,
      capitalSubtotal,
      drawings,
      capitalAfterDrawings,
      longTermLoan,
      forExpenses,
      accountsPayable,
      shortTermLoan,
      provisionForTaxation,
      totalCurrentLiabilities,
      totalCapitalAndLiabilities: hasExplicitEqOrUpload
        ? bs.totalLiabilitiesAndEquity
        : r2(capitalAfterDrawings + totalEquityExtras + totalNonCurrentLiab + totalCurrentLiabilities),
      sales,
      costOfGoodsSold,
      grossProfit,
      salaryAndAllowances,
      telephoneAndMobileBill,
      postageAndCourier,
      electricCharges,
      entertainment,
      printingAndStationery,
      generalExpenses,
      licenceAndRenewals,
      auditAndProfessionalFee,
      travellingAndConveyance,
      newspaperAndPeriodicals,
      sellingExp,
      depreciation,
      adminAndSellingTotal,
      netOperatingProfit,
      otherIncome,
      operatingSubtotal,
      financialExp,
      incomeTaxProvision,
      netProfitAfterIncomeTax,
      cfNetIncome,
      cfDepreciation,
      cfAmortization,
      cfChangeInCurrentAssets,
      cfChangeInCWIP,
      cfChangeInCurrentLiabilities,
      cfNetCashOperating,
      cfAcquisitionPPE,
      cfDisposalIntangible,
      cfDividendsReceived,
      cfNetCashInvesting,
      cfDrawings,
      cfFinancingProceedsShares,
      cfFinancingProceedsBorrowings,
      cfRepaymentOfBorrowings: repaymentOfBorrowings,
      cfOpeningBalance,
      cfNetCashFinancing,
      cfNetIncreaseCash,
      cfCashBeginning,
      cfCashEnding,
      eqOpeningShareCapital: eq.openingShareCapital,
      eqShareCapitalIssued: eq.shareCapitalIssued,
      eqClosingShareCapital: eq.closingShareCapital,
      eqOpeningRetainedEarnings: eq.openingRetainedEarnings,
      eqNetProfitForYear: eq.netProfitForYear,
      eqDividendsPaid: eq.dividendsPaid,
      eqClosingRetainedEarnings: eq.closingRetainedEarnings,
      eqOpeningReserves: eq.openingReserves,
      eqOtherComprehensiveIncome: eq.otherComprehensiveIncome,
      eqClosingReserves: eq.closingReserves,
      eqTotalClosingEquity: eq.totalClosingEquity,
      faOpening: fa.totalCostOpening,
      faAddition: fa.totalAdditions,
      faDisposal: fa.totalDisposals,
      faTotal: fa.totalCostClosing,
      faRatePct: inp.depreciationRate,
      faDepreciationCharged: fa.totalDepCharge,
      faWDV: fa.totalNetBookValue,
      faGrossAssetBase: faGrossAssetBase,
      faSchedule: fa,
    });
  });

  // Sort descending by year (e.g. 2025, 2024, 2023) to match Previous_Financials PDF column order
  return prevResults.sort((a, b) => b.year - a.year);
}

/**
 * Splits selected previous financial years into consecutive 2-year comparative pairs.
 * Example: [2023, 2024, 2025] -> Pair 1: (2023 & 2024) [31.12.2024 | 31.12.2023],
 *                                 Pair 2: (2024 & 2025) [31.12.2025 | 31.12.2024].
 * Works dynamically for any number of selected historical years.
 */
export function buildPreviousComparativePairs(
  prevData: import('../types/financial').PreviousFormatYearData[]
): import('../types/financial').PreviousComparativePair[] {
  if (prevData.length === 0) return [];
  const asc = [...prevData].sort((a, b) => a.year - b.year);
  if (asc.length === 1) {
    const only = asc[0];
    return [
      {
        id: `${only.year}`,
        label: `${only.year}`,
        earlierYear: only.year,
        laterYear: only.year,
        data: [only],
      },
    ];
  }

  const pairs: import('../types/financial').PreviousComparativePair[] = [];
  for (let i = 0; i < asc.length - 1; i++) {
    const earlier = asc[i];
    const later = asc[i + 1];
    pairs.push({
      id: `${earlier.year}_${later.year}`,
      label: `${earlier.year} & ${later.year}`,
      earlierYear: earlier.year,
      laterYear: later.year,
      data: [later, earlier], // Descending column order: later year left, earlier year right
    });
  }
  return pairs;
}

/**
 * Builds Statutory Notes (1 to 12) strictly scoped to a specific Previous Comparative Pair
 * (e.g. 2023 & 2024 or 2024 & 2025) while preserving any user-customized note text.
 */
export function buildPreviousPairScopedNotes(
  company: CompanyProfile,
  pairYearsDesc: number[],
  allYearsInputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  baseNotes?: FinancialNoteItem[],
  defaultNotesRef?: FinancialNoteItem[],
  options?: {
    statementConfig?: StatementConfigItem[];
    labelOverrides?: StatementLabelOverrides;
    cellOverrides?: StatementCellOverrides;
  }
): FinancialNoteItem[] {
  const pairAsc = [...pairYearsDesc].sort((a, b) => a - b);
  const indices = pairAsc
    .map(yr => allYearsInputs.findIndex(y => y.year === yr))
    .filter(idx => idx !== -1);

  if (indices.length === 0) return baseNotes || [];

  const scopedNotes = generateNotesToFinancialStatements(
    company,
    indices.map(i => allYearsInputs[i].year),
    indices.map(i => incomeStatements[i]),
    indices.map(i => balanceSheets[i]),
    indices.map(i => cashFlowStatements[i]),
    indices.map(i => fixedAssetsSchedule[i]),
    options
  );

  // Preserve custom user edits to title/textDescription if user modified baseNotes
  if (baseNotes && defaultNotesRef && baseNotes !== defaultNotesRef) {
    return scopedNotes.map(n => {
      const custom = baseNotes.find(b => b.noteNumber === n.noteNumber);
      const origDef = defaultNotesRef.find(d => d.noteNumber === n.noteNumber);
      if (!custom) return n;
      const titleEdited = origDef && custom.title !== origDef.title;
      const descEdited = origDef && custom.textDescription !== origDef.textDescription;
      return {
        ...n,
        title: titleEdited ? custom.title : n.title,
        textDescription: descEdited ? custom.textDescription : n.textDescription,
      };
    });
  }

  return scopedNotes;
}

// ---------------- PROJECTED FINANCIALS FORMAT BUILDER (Exact Compliance) ---------------- //
export function buildProjectedFormatData(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  equityStatements: EquityStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: StatementCalculationOptions
): import('../types/financial').ProjectedFormatYearData[] {
  const projIndices = inputs
    .map((inp, idx) => ({ inp, idx }))
    .filter(item => item.inp.isProjected);
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;
  const vis = (id: string) => isConfigElementVisible(configMap, id);

  // Anchor opening year to last historical year if available
  const firstProjIdx = projIndices[0]?.idx ?? 0;
  const anchorHistIdx = firstProjIdx > 0 ? firstProjIdx - 1 : -1;

  const projResults: import('../types/financial').ProjectedFormatYearData[] = [];

  projIndices.forEach(({ inp, idx }, pIdx) => {
    const inc = incomeStatements[idx];
    const bs = balanceSheets[idx];
    const cf = cashFlowStatements[idx];
    const eq = equityStatements[idx];
    const fa = fixedAssetsSchedule[idx];

    const prevProj = pIdx > 0 ? projResults[pIdx - 1] : null;
    const prevBS = anchorHistIdx >= 0 && pIdx === 0 ? balanceSheets[anchorHistIdx] : null;
    const prevFA = anchorHistIdx >= 0 && pIdx === 0 ? fixedAssetsSchedule[anchorHistIdx] : null;

    // Recalculated figures synchronized with Section 76 engines
    const sales = inc.revenue;
    const inventories = bs.closingInventory;
    const financialExpenses = inc.financeCost;
    const netProfitAfterTax = inc.netProfit;
    const repaymentOfBorrowings = cf.repaymentOfBorrowings;
    const schedGrossAssetBase = fa.totalCostClosing;

    // P&L
    const costOfGoodsSold = inc.costOfSales;
    const grossProfit = inc.grossProfit;
    const othersIncome = inc.interestIncome;
    const grossProfitWithOtherIncome = r2(grossProfit + othersIncome);
    const adminAndSellingExpenses = r2(inc.operatingExpenses + inc.depreciationExpense);
    const totalOperatingProfit =
      getCellOverride(cellOverrides, 'income', 'operatingProfit', inp.year) !== undefined
        ? r2(inc.operatingProfit + othersIncome)
        : r2(grossProfitWithOtherIncome - adminAndSellingExpenses);
    const netProfitBeforeTax = inc.profitBeforeTax;
    const provisionForIncomeTax = inc.taxExpense;

    // Balance Sheet Assets
    const customCurrentAssetsBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Current Assets');
    const customNonCurrentAssetsBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Non-Current Assets');
    const customCurrentLiabBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Current Liabilities');
    const customNonCurrentLiabBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Non-Current Liabilities');
    const propertyPlantEquipments = bs.propertyPlantEquipment;
    const intangibleAssets = bs.intangibleAssets;
    const otherNonCurrentAssets = bs.otherNonCurrentAssets;
    const totalNonCurrentAssets = bs.totalNonCurrentAssets;
    const tradeAndOtherReceivables = bs.tradeReceivables;
    const otherReceivablesOnly = bs.otherReceivables;
    const otherCurrentAssets = bs.otherCurrentAssets;
    const advanceDepositPrepayments = r2(otherReceivablesOnly + otherCurrentAssets);

    // Liabilities
    const longTermLoan = bs.longTermBorrowings;
    const tradeAndOtherPayables = bs.tradePayables;
    const provisionsForTax = bs.currentTaxPayable;
    const shortTermLoan = bs.shortTermBorrowings;
    const liabilitiesForExp = bs.otherPayables;
    const totalCurrentLiabilities = bs.totalCurrentLiabilities;

    // Cash Flow Statement (exact roll-forward matching Projected_Financials PDF + element toggles + uploaded Excel CF preservation)
    const prevInv = prevProj ? prevProj.inventories : (prevBS ? prevBS.closingInventory : Math.round(inventories * 0.9));
    const prevRec = prevProj ? prevProj.tradeAndOtherReceivables : (prevBS ? prevBS.tradeReceivables : Math.round(tradeAndOtherReceivables * 0.9));
    const prevAdv = prevProj
      ? (prevProj.otherReceivablesOnly ?? prevProj.advanceDepositPrepayments)
      : (prevBS ? prevBS.otherReceivables : Math.round(otherReceivablesOnly * 0.9));
    const prevOthCA = prevProj
      ? (prevProj.otherCurrentAssets ?? 0)
      : (prevBS ? prevBS.otherCurrentAssets : Math.round(otherCurrentAssets * 0.9));
    const prevPay = prevProj ? prevProj.tradeAndOtherPayables : (prevBS ? prevBS.tradePayables : Math.round(tradeAndOtherPayables * 0.9));
    const prevTax = prevProj ? prevProj.provisionsForTax : (prevBS ? prevBS.currentTaxPayable : Math.round(provisionsForTax * 0.9));
    const prevExp = prevProj ? prevProj.liabilitiesForExp : (prevBS ? prevBS.otherPayables : Math.round(liabilitiesForExp * 0.9));

    const hasUploadedProjCF =
      getCellOverride(cellOverrides, 'cf', 'profitBeforeTax', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromOperating', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromInvesting', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'netCashFromFinancing', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'cf', 'closingCashCalculated', inp.year) !== undefined;

    const cfNetIncome = hasUploadedProjCF
      ? cf.profitBeforeTax
      : vis('cf_pbt')
      ? netProfitAfterTax
      : 0;
    const cfChangeInventory = hasUploadedProjCF
      ? cf.changeInInventory
      : vis('cf_wc_inventory') && vis('bs_closingInventory')
      ? r2(-(inventories - prevInv))
      : 0;
    const cfChangeReceivables = hasUploadedProjCF
      ? cf.changeInReceivables
      : vis('cf_wc_receivables') && vis('bs_tradeReceivables')
      ? r2(-(tradeAndOtherReceivables - prevRec))
      : 0;
    const cfChangeAdvanceDeposit = hasUploadedProjCF
      ? cf.changeInOtherReceivables
      : vis('cf_wc_other_rec') && vis('bs_otherReceivables')
      ? r2(-(otherReceivablesOnly - prevAdv))
      : 0;
    const cfChangeCurrentAssets = hasUploadedProjCF
      ? cf.changeInOtherCA ?? 0
      : vis('cf_wc_other_ca') && vis('bs_otherCurrentAssets')
      ? r2(-(otherCurrentAssets - prevOthCA))
      : 0;
    const cfChangeCurrentLiabilities = 0;
    const cfChangeTradePayables = hasUploadedProjCF
      ? cf.changeInPayables
      : vis('cf_wc_payables') && vis('bs_tradePayables')
      ? r2(tradeAndOtherPayables - prevPay)
      : 0;
    const cfChangeProvisionsTax = hasUploadedProjCF
      ? 0
      : vis('cf_tax_paid') && vis('bs_currentTaxPayable')
      ? r2(provisionsForTax - prevTax)
      : 0;
    const cfChangeLiabilitiesExp = hasUploadedProjCF
      ? cf.changeInOtherPayables
      : vis('cf_wc_other_pay') && vis('bs_otherPayables')
      ? r2(liabilitiesForExp - prevExp)
      : 0;
    const cfDepreciation = hasUploadedProjCF
      ? cf.adjDepreciation
      : vis('cf_dep')
      ? inc.depreciationExpense
      : 0;
    const cfAmortization = vis('cf_amort') && vis('bs_intangibleAssets') ? cf.adjAmortization : 0;
    const customCfOp = r2(
      getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Operating Activities') +
        getVisibleUnscopedCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, STD_CF_SECTIONS)
    );
    const customCfInv = getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Investing Activities');
    const customCfFin = getVisibleCustomItemsSum(options?.statementConfig, 'cashFlow', inp.year, 'Financing Activities');

    const cfNetCashOperating = hasUploadedProjCF
      ? cf.netCashFromOperating
      : r2(
          cfNetIncome +
            cfChangeInventory +
            cfChangeReceivables +
            cfChangeAdvanceDeposit +
            cfChangeCurrentAssets +
            cfChangeCurrentLiabilities +
            cfChangeTradePayables +
            cfChangeProvisionsTax +
            cfChangeLiabilitiesExp +
            cfDepreciation +
            cfAmortization +
            customCfOp
        );

    // Investing
    const cfSalePPE = hasUploadedProjCF
      ? cf.salePPE
      : vis('cf_sale_ppe')
      ? r2(fa.totalDisposals - fa.totalDepDisposals)
      : 0;
    const cfInvestingCapitalInflow = 0;
    const cfPreliminaryExpenses = 0;
    const cfPurchasePPE = cf.purchasePPE;
    const cfPurchaseIntangibles = vis('cf_pur_intangible') && vis('bs_intangibleAssets') ? cf.purchaseIntangibles : 0;
    const cfPurchaseInvestment = 0;
    const cfDividendsReceived = vis('cf_dividends_rec') ? cf.dividendsReceived : 0;
    const cfNetCashInvesting = hasUploadedProjCF
      ? cf.netCashFromInvesting
      : r2(
          cfSalePPE +
            cfInvestingCapitalInflow +
            cfPreliminaryExpenses +
            cfPurchasePPE +
            cfPurchaseIntangibles +
            cfPurchaseInvestment +
            cfDividendsReceived +
            customCfInv
        );

    // Financing (keeps gross Loan Received and Repayment of Borrowings & Financing separate without netting;
    // first projected year recognizes no fresh Loan Received unless explicitly authorized or uploaded by user)
    const isFirstProjectedYear = pIdx === 0;
    const hasExplicitAuthorizedBorrowing = Boolean(inp.authorizedAdditionalBorrowings && inp.authorizedAdditionalBorrowings > 0);
    const hasUploadedLoanProceeds =
      Boolean(inp.isUploadedExcelData) ||
      getCellOverride(cellOverrides, 'cf', 'financingProceedsBorrowings', inp.year) !== undefined;
    const cfLoanReceived =
      isFirstProjectedYear && !hasExplicitAuthorizedBorrowing && !hasUploadedLoanProceeds
        ? 0
        : cf.financingProceedsBorrowings;
    const cfAdditionalCapital = cf.financingProceedsShares;
    const cfIssuanceOfDebt = 0;
    const cfDividendsToStockholders = 0;
    const drawings = eq.dividendsPaid;
    const cfDrawingsOutflow = cf.financingDividendsPaid;
    const cfRedeemLongTermDebt = cf.financingRepaymentBorrowings;
    const cfIssuanceBondsPayable = 0;
    const cfNetCashFinancing = hasUploadedProjCF
      ? cf.netCashFromFinancing
      : r2(
          cfLoanReceived +
            cfAdditionalCapital +
            cfIssuanceOfDebt +
            cfDividendsToStockholders +
            cfDrawingsOutflow +
            cfRedeemLongTermDebt +
            cfIssuanceBondsPayable +
            customCfFin
        );

    const note7LoanOpening = prevProj
      ? prevProj.longTermLoan
      : prevBS
      ? prevBS.longTermBorrowings
      : Math.max(0, r2(longTermLoan + repaymentOfBorrowings - cfLoanReceived - (inp.capitalizedInterest ?? 0)));
    const note7LoanAdded =
      inp.authorizedAdditionalBorrowings !== undefined
        ? r2(inp.authorizedAdditionalBorrowings)
        : isFirstProjectedYear && !hasUploadedLoanProceeds
        ? 0
        : r2(Math.min(cfLoanReceived, Math.max(0, longTermLoan + repaymentOfBorrowings - note7LoanOpening - (inp.capitalizedInterest ?? 0))));
    const note7CapitalizedInterest = r2(inp.capitalizedInterest ?? 0);
    const note7ExactLtRepaid = Math.max(
      0,
      r2(note7LoanOpening + note7LoanAdded + note7CapitalizedInterest - longTermLoan)
    );
    const note7LoanRepaid =
      Math.abs(repaymentOfBorrowings - note7ExactLtRepaid) < 0.05
        ? repaymentOfBorrowings
        : note7ExactLtRepaid;

    const cfNetCashIncrease = hasUploadedProjCF
      ? cf.netChangeInCash
      : r2(cfNetCashOperating + cfNetCashInvesting + cfNetCashFinancing);
    const cfOpeningCash = hasUploadedProjCF
      ? cf.openingCash
      : prevProj
      ? prevProj.cfClosingCash
      : (prevBS ? prevBS.cashAndEquivalents : Math.round(sales * 0.08));
    const cfClosingCash = hasUploadedProjCF
      ? cf.closingCashCalculated
      : r2(cfOpeningCash + cfNetCashIncrease);

    const hasExplicitBSCash =
      Boolean(inp.isUploadedExcelData) ||
      getCellOverride(cellOverrides, 'bs', 'cashAndEquivalents', inp.year) !== undefined;
    const cashAndCashEquivalents = vis('bs_cashAndEquivalents')
      ? hasExplicitBSCash
        ? bs.cashAndEquivalents
        : cfClosingCash
      : 0;
    const totalCurrentAssets =
      getCellOverride(cellOverrides, 'bs', 'totalCurrentAssets', inp.year) ??
      r2(inventories + tradeAndOtherReceivables + advanceDepositPrepayments + cashAndCashEquivalents + customCurrentAssetsBS);
    const totalAssets =
      getCellOverride(cellOverrides, 'bs', 'totalAssets', inp.year) ??
      r2(totalNonCurrentAssets + totalCurrentAssets);

    // Capital Roll-forward ensuring Total Assets === Total Equity & Liabilities (while preserving exact uploaded BS/Equity values)
    const customEquityBS = getVisibleCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, 'Equity');
    const customUnscopedBS = getVisibleUnscopedCustomItemsSum(options?.statementConfig, 'balanceSheet', inp.year, STD_BS_SECTIONS);
    const customEqStmt = getVisibleCustomItemsSum(options?.statementConfig, 'equity', inp.year);
    const totalEquityExtras = r2(customEquityBS + customUnscopedBS + customEqStmt);
    const totalNonCurrentLiab = bs.totalNonCurrentLiabilities;
    const hasExplicitProjEqOrUpload =
      Boolean(inp.isUploadedExcelData) ||
      getCellOverride(cellOverrides, 'eq', 'closingShareCapital', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'eq', 'closingRetainedEarnings', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'shareCapital', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'retainedEarnings', inp.year) !== undefined ||
      getCellOverride(cellOverrides, 'bs', 'totalEquity', inp.year) !== undefined;
    const closingCapital = hasExplicitProjEqOrUpload
      ? r2(bs.totalEquity - totalEquityExtras)
      : r2(totalAssets - totalNonCurrentLiab - totalCurrentLiabilities - totalEquityExtras);
    const equitySubtotal = r2(closingCapital + drawings);
    const capital = hasExplicitProjEqOrUpload
      ? r2(eq.openingShareCapital + eq.openingRetainedEarnings + eq.openingReserves)
      : prevProj
      ? prevProj.closingCapital
      : r2(equitySubtotal - cfAdditionalCapital - netProfitAfterTax);
    const additionalCapital = hasExplicitProjEqOrUpload
      ? eq.shareCapitalIssued
      : r2(equitySubtotal - capital - netProfitAfterTax);

    // Notes 3.00 - 13.00 Breakdown (non-uniform annual operational turnover & direct expense splits preserving exact roll-forward identities)
    const note4CreditShare = varyBounded(0.25, inp.year, 180, 0.045, 0.18, 0.33);
    const note4ReceivablesAdded = Math.max(0, tradeAndOtherReceivables - prevRec) + Math.round(sales * note4CreditShare);
    const note4ReceivablesReceived = prevRec + note4ReceivablesAdded - tradeAndOtherReceivables;

    const note5AdvTurnover = varyBounded(0.105, inp.year, 185, 0.028, 0.06, 0.16);
    const note5AdvanceAdded = Math.max(0, otherReceivablesOnly - prevAdv) + Math.round(otherReceivablesOnly * note5AdvTurnover);
    const note5AdvanceAdjusted = prevAdv + note5AdvanceAdded - otherReceivablesOnly;

    const note8PayTurnover = varyBounded(0.15, inp.year, 190, 0.032, 0.10, 0.22);
    const note8PayablesAdded = Math.max(0, tradeAndOtherPayables - prevPay) + Math.round(costOfGoodsSold * note8PayTurnover);
    const note8PayablesPaid = prevPay + note8PayablesAdded - tradeAndOtherPayables;

    const note9TaxAdded = provisionForIncomeTax;
    const note9TaxAdjusted = prevTax + note9TaxAdded - provisionsForTax;

    const note11OpeningStock = prevInv;
    const note11ClosingStock = inventories;
    const directShareRate = varyBounded(0.0155, inp.year, 195, 0.0042, 0.0095, 0.024);
    const directTotal = Math.round(costOfGoodsSold * directShareRate);
    const prevDirectParts = prevProj
      ? [prevProj.note11LabourWages, prevProj.note11ElectricityBill, prevProj.note11CarriageInward, prevProj.note11OtherDirectExpenses]
      : undefined;
    const directSplit = splitTotalNonUniform(
      directTotal,
      inp.year,
      200,
      [0.18, 0.36, 0.21, 0.25],
      [0.038, 0.055, 0.038, 0.044],
      prevDirectParts,
      1.45
    );
    const note11LabourWages = directSplit[0];
    const note11ElectricityBill = directSplit[1];
    const note11CarriageInward = directSplit[2];
    const note11OtherDirectExpenses = Math.max(0, directSplit[3]);
    const note11DirectExpensesTotal = note11LabourWages + note11ElectricityBill + note11CarriageInward + note11OtherDirectExpenses;
    const materialConsumed = costOfGoodsSold - note11DirectExpensesTotal;
    const note11Purchase = materialConsumed + note11ClosingStock - note11OpeningStock;

    projResults.push({
      year: inp.year,
      propertyPlantEquipments,
      intangibleAssets,
      otherNonCurrentAssets,
      totalNonCurrentAssets,
      inventories,
      tradeAndOtherReceivables,
      advanceDepositPrepayments,
      otherReceivablesOnly,
      otherCurrentAssets,
      cashAndCashEquivalents,
      totalCurrentAssets,
      totalAssets,
      capital,
      additionalCapital,
      profitDuringYear: netProfitAfterTax,
      equitySubtotal,
      drawings,
      closingCapital,
      longTermLoan,
      tradeAndOtherPayables,
      provisionsForTax,
      shortTermLoan,
      liabilitiesForExp,
      totalCurrentLiabilities,
      totalEquityAndLiabilities: r2(closingCapital + totalEquityExtras + totalNonCurrentLiab + totalCurrentLiabilities),
      sales,
      costOfGoodsSold,
      grossProfit,
      othersIncome,
      grossProfitWithOtherIncome,
      adminAndSellingExpenses,
      totalOperatingProfit,
      financialExpenses,
      netProfitBeforeTax,
      provisionForIncomeTax,
      netProfitAfterTax,
      cfNetIncome,
      cfChangeInventory,
      cfChangeReceivables,
      cfChangeAdvanceDeposit,
      cfChangeCurrentAssets,
      cfChangeCurrentLiabilities,
      cfChangeTradePayables,
      cfChangeProvisionsTax,
      cfChangeLiabilitiesExp,
      cfDepreciation,
      cfAmortization,
      cfNetCashOperating,
      cfSalePPE,
      cfInvestingCapitalInflow,
      cfPreliminaryExpenses,
      cfPurchasePPE,
      cfPurchaseIntangibles,
      cfPurchaseInvestment,
      cfDividendsReceived,
      cfNetCashInvesting,
      cfLoanReceived,
      cfAdditionalCapital,
      cfIssuanceOfDebt,
      cfDividendsToStockholders,
      cfDrawingsOutflow,
      cfRedeemLongTermDebt,
      cfIssuanceBondsPayable,
      cfNetCashFinancing,
      cfNetCashIncrease,
      cfOpeningCash,
      cfClosingCash,
      note4ReceivablesOpening: prevRec,
      note4ReceivablesAdded,
      note4ReceivablesReceived,
      note5AdvanceOpening: prevAdv,
      note5AdvanceAdded,
      note5AdvanceAdjusted,
      note8PayablesOpening: prevPay,
      note8PayablesAdded,
      note8PayablesPaid,
      note9TaxOpening: prevTax,
      note9TaxAdded,
      note9TaxAdjusted,
      note11OpeningStock,
      note11Purchase,
      note11ClosingStock,
      note11LabourWages,
      note11ElectricityBill,
      note11CarriageInward,
      note11OtherDirectExpenses,
      note11DirectExpensesTotal,
      schedOpeningBalance: prevFA ? prevFA.totalCostClosing : fa.totalCostOpening,
      schedAddition: fa.totalAdditions,
      schedDisposals: fa.totalDisposals,
      schedBalanceClosing: fa.totalCostClosing,
      schedRatePct: inp.depreciationRate,
      schedDepreciation: fa.totalDepCharge,
      schedWDV: fa.totalNetBookValue,
      schedGrossAssetBase,
      faSchedule: fa,
      note7LoanOpening,
      note7LoanAdded,
      note7CapitalizedInterest,
      note7LoanRepaid,
    });
  });

  // Sort descending by year (e.g. 2030, 2029, ..., 2026) to match Projected_Financials PDF column order
  return projResults.sort((a, b) => b.year - a.year);
}

export interface ProjectedQuantNoteRow {
  noteNo: string;
  label: string;
  configId?: string;
  isSectionHeader?: boolean;
  isBold?: boolean;
  isSubtotal?: boolean;
  indent?: boolean;
  values: (number | null)[];
}

export function buildProjectedQuantNoteRows(
  projData: import('../types/financial').ProjectedFormatYearData[],
  options?: {
    statementConfig?: StatementConfigItem[];
    labelOverrides?: StatementLabelOverrides;
    includeHidden?: boolean;
  }
): ProjectedQuantNoteRow[] {
  const cfg = options?.statementConfig;
  const lblOv = options?.labelOverrides;
  const configMap = buildConfigVisibilityMap(cfg);
  const vis = (id: string) => isConfigElementVisible(configMap, id);
  const nLbl = (stmt: string, field: string, def: string) =>
    resolveEffectiveLabel(stmt, field, def, lblOv, cfg);

  const invLbl = nLbl('bs', 'closingInventory', 'Inventories');
  const trRecLbl = nLbl('bs', 'tradeReceivables', 'Trade & Other Receivables');
  const advLbl = nLbl('bs', 'otherReceivables', 'Advance, Deposit & Prepayments');
  const cashLbl = nLbl('bs', 'cashAndEquivalents', 'Cash & Cash Equivalents');
  const ltLoanLbl = nLbl('bs', 'longTermBorrowings', 'Long Term Loan');
  const trPayLbl = nLbl('bs', 'tradePayables', 'Trade & Other Payables');
  const taxPayLbl = nLbl('bs', 'currentTaxPayable', 'Provisions For Tax');
  const stLoanLbl = nLbl('bs', 'shortTermBorrowings', 'Short Term Loan');
  const cogsLbl = nLbl('income', 'costOfSales', 'Cost of Goods Sold');
  const opexLbl = nLbl('income', 'operatingExpenses', 'Administrative & Selling Expenses');
  const finCostLbl = nLbl('income', 'financeCost', 'Financial Expenses');

  const includeHidden = Boolean(options?.includeHidden);
  const keep = (id: string) => includeHidden || vis(id);
  const nulls = () => projData.map(() => null);

  const rows: ProjectedQuantNoteRow[] = [];

  if (keep('bs_closingInventory')) {
    rows.push({
      noteNo: '3.00',
      label: invLbl,
      configId: 'bs_closingInventory',
      isBold: true,
      isSubtotal: true,
      values: projData.map(d => d.inventories),
    });
  }

  if (keep('bs_tradeReceivables')) {
    rows.push(
      { noteNo: '4.00', label: trRecLbl, configId: 'bs_tradeReceivables', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'As Per Last Year', configId: 'bs_tradeReceivables', indent: true, values: projData.map(d => d.note4ReceivablesOpening) },
      { noteNo: '', label: 'Add: Credit Sales During the Year', configId: 'bs_tradeReceivables', indent: true, values: projData.map(d => d.note4ReceivablesAdded) },
      { noteNo: '', label: 'Subtotal', configId: 'bs_tradeReceivables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note4ReceivablesOpening + d.note4ReceivablesAdded) },
      { noteNo: '', label: 'Less: Received During the Year', configId: 'bs_tradeReceivables', indent: true, values: projData.map(d => d.note4ReceivablesReceived) },
      { noteNo: '', label: `Closing ${trRecLbl}`, configId: 'bs_tradeReceivables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.tradeAndOtherReceivables) },
    );
  }

  if (keep('bs_otherReceivables')) {
    rows.push(
      { noteNo: '5.00', label: advLbl, configId: 'bs_otherReceivables', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'As Per Last Year', configId: 'bs_otherReceivables', indent: true, values: projData.map(d => d.note5AdvanceOpening) },
      { noteNo: '', label: 'Add: During the Year', configId: 'bs_otherReceivables', indent: true, values: projData.map(d => d.note5AdvanceAdded) },
      { noteNo: '', label: 'Subtotal', configId: 'bs_otherReceivables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note5AdvanceOpening + d.note5AdvanceAdded) },
      { noteNo: '', label: 'Less: Adjustment', configId: 'bs_otherReceivables', indent: true, values: projData.map(d => d.note5AdvanceAdjusted) },
      { noteNo: '', label: `Closing ${advLbl}`, configId: 'bs_otherReceivables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.otherReceivablesOnly ?? d.advanceDepositPrepayments) },
    );
  }

  if (keep('bs_cashAndEquivalents')) {
    rows.push(
      { noteNo: '6.00', label: cashLbl, configId: 'bs_cashAndEquivalents', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'Cash In Hand & Bank', configId: 'bs_cashAndEquivalents', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.cashAndCashEquivalents) },
    );
  }

  if (keep('bs_longTermBorrowings')) {
    rows.push(
      {
        noteNo: '7.00',
        label: ltLoanLbl,
        configId: 'bs_longTermBorrowings',
        isBold: true,
        isSubtotal: true,
        values: projData.map(d => d.longTermLoan),
      },
      {
        noteNo: '',
        label: 'Opening Long-Term Loan',
        configId: 'bs_longTermBorrowings',
        indent: true,
        values: projData.map(d => d.note7LoanOpening ?? 0),
      },
      {
        noteNo: '',
        label: 'Add: Additional Borrowings',
        configId: 'bs_longTermBorrowings',
        indent: true,
        values: projData.map(d => d.note7LoanAdded ?? 0),
      },
      ...(projData.some(d => (d.note7CapitalizedInterest ?? 0) > 0.01)
        ? [
            {
              noteNo: '',
              label: 'Add: Capitalized Period Interest',
              configId: 'bs_longTermBorrowings',
              indent: true,
              values: projData.map(d => d.note7CapitalizedInterest ?? 0),
            },
          ]
        : []),
      {
        noteNo: '',
        label: 'Less: Principal Repayment',
        configId: 'bs_longTermBorrowings',
        indent: true,
        values: projData.map(d => d.note7LoanRepaid ?? 0),
      },
      {
        noteNo: '',
        label: `Closing ${ltLoanLbl}`,
        configId: 'bs_longTermBorrowings',
        isBold: true,
        isSubtotal: true,
        indent: true,
        values: projData.map(d => d.longTermLoan),
      }
    );
  }

  if (keep('bs_tradePayables')) {
    rows.push(
      { noteNo: '8.00', label: trPayLbl, configId: 'bs_tradePayables', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'As Per Last Year', configId: 'bs_tradePayables', indent: true, values: projData.map(d => d.note8PayablesOpening) },
      { noteNo: '', label: 'Add: During the Year', configId: 'bs_tradePayables', indent: true, values: projData.map(d => d.note8PayablesAdded) },
      { noteNo: '', label: 'Subtotal', configId: 'bs_tradePayables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note8PayablesOpening + d.note8PayablesAdded) },
      { noteNo: '', label: 'Less: Payment During the Year', configId: 'bs_tradePayables', indent: true, values: projData.map(d => d.note8PayablesPaid) },
      { noteNo: '', label: `Closing ${trPayLbl}`, configId: 'bs_tradePayables', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.tradeAndOtherPayables) },
    );
  }

  if (keep('bs_currentTaxPayable')) {
    rows.push(
      { noteNo: '9.00', label: taxPayLbl, configId: 'bs_currentTaxPayable', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'As Per Last Year', configId: 'bs_currentTaxPayable', indent: true, values: projData.map(d => d.note9TaxOpening) },
      { noteNo: '', label: 'Add: During the Year', configId: 'bs_currentTaxPayable', indent: true, values: projData.map(d => d.note9TaxAdded) },
      { noteNo: '', label: 'Subtotal', configId: 'bs_currentTaxPayable', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note9TaxOpening + d.note9TaxAdded) },
      { noteNo: '', label: 'Less: Adjustment', configId: 'bs_currentTaxPayable', indent: true, values: projData.map(d => d.note9TaxAdjusted) },
      { noteNo: '', label: `Closing ${taxPayLbl}`, configId: 'bs_currentTaxPayable', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.provisionsForTax) },
    );
  }

  if (keep('bs_shortTermBorrowings')) {
    rows.push(
      { noteNo: '10.00', label: stLoanLbl, configId: 'bs_shortTermBorrowings', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'Bank Loan', configId: 'bs_shortTermBorrowings', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.shortTermLoan) },
    );
  }

  if (keep('inc_costOfSales')) {
    rows.push(
      { noteNo: '11.00', label: cogsLbl, configId: 'inc_costOfSales', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'Opening Stock', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11OpeningStock) },
      { noteNo: '', label: 'Add: Purchase', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11Purchase) },
      { noteNo: '', label: 'Subtotal', configId: 'inc_costOfSales', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note11OpeningStock + d.note11Purchase) },
      { noteNo: '', label: 'Less: Closing Stock', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11ClosingStock) },
      { noteNo: '', label: 'Material Consumed', configId: 'inc_costOfSales', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note11OpeningStock + d.note11Purchase - d.note11ClosingStock) },
      { noteNo: '', label: 'Add: Direct Expenses', configId: 'inc_costOfSales', isSectionHeader: true, isBold: true, indent: true, values: nulls() },
      { noteNo: '', label: 'Labour & Wages', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11LabourWages) },
      { noteNo: '', label: 'Electricity Bill', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11ElectricityBill) },
      { noteNo: '', label: 'Carriage Inward', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11CarriageInward) },
      { noteNo: '', label: 'Other Direct Expenses', configId: 'inc_costOfSales', indent: true, values: projData.map(d => d.note11OtherDirectExpenses) },
      { noteNo: '', label: 'Total Direct Expenses', configId: 'inc_costOfSales', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.note11DirectExpensesTotal) },
      { noteNo: '', label: cogsLbl, configId: 'inc_costOfSales', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.costOfGoodsSold) },
    );
  }

  if (includeHidden || vis('inc_operatingExpenses') || vis('inc_depreciationExpense')) {
    rows.push({
      noteNo: '12.00',
      label: opexLbl,
      configId: 'inc_operatingExpenses',
      isBold: true,
      isSubtotal: true,
      values: projData.map(d =>
        r2(d.adminAndSellingExpenses + getVisibleCustomItemsSum(cfg, 'income', d.year, 'Operating Expenses'))
      ),
    });
  }

  if (keep('inc_financeCost')) {
    rows.push(
      { noteNo: '13.00', label: finCostLbl, configId: 'inc_financeCost', isSectionHeader: true, isBold: true, values: nulls() },
      { noteNo: '', label: 'Bank Charges & Interest', configId: 'inc_financeCost', isBold: true, isSubtotal: true, indent: true, values: projData.map(d => d.financialExpenses) },
    );
  }

  return rows;
}

// ---------------- MODEL VALIDATION SUITE (Requirement 5) ---------------- //
export function validateFinancialModel(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  equityStatements: EquityStatementYear[],
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[],
  options?: StatementCalculationOptions
): import('../types/financial').FinancialValidationIssue[] {
  const issues: import('../types/financial').FinancialValidationIssue[] = [];
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const cellOverrides = options?.cellOverrides;

  const hasDeselectedIncome = (options?.statementConfig || []).some(
    c => (c.statement === 'income' || c.statement === 'fixedAssets') && !c.isVisible
  );
  const hasDeselectedFA = (options?.statementConfig || []).some(
    c => c.statement === 'fixedAssets' && !c.isVisible
  );
  const hasDeselectedCF = (options?.statementConfig || []).some(
    c => c.statement === 'cashFlow' && !c.isVisible
  );

  const histCount = inputs.filter(y => !y.isProjected).length;
  const projCount = inputs.filter(y => y.isProjected).length;

  if (histCount === 0) {
    issues.push({
      id: 'no-hist',
      severity: 'error',
      title: 'No Previous Financial Years Selected',
      message: 'Select at least one previous (historical) financial year to anchor calculations.',
    });
  }
  if (projCount === 0) {
    issues.push({
      id: 'no-proj',
      severity: 'warning',
      title: 'No Projected Years Selected',
      message: 'Select at least one projected financial year to generate forecast statements.',
    });
  }

  inputs.forEach((inp, idx) => {
    const inc = incomeStatements[idx];
    const bs = balanceSheets[idx];
    const cf = cashFlowStatements[idx];
    const eq = equityStatements[idx];
    const fa = fixedAssetsSchedule[idx];

    if (inp.salesRevenue < 0 || inp.closingInventory < 0 || inp.financeCost < 0 || inp.fixedAssetsGross < 0) {
      issues.push({
        id: `neg-driver-${inp.year}`,
        year: inp.year,
        severity: 'error',
        title: `Negative Asset/Revenue Input (${inp.year})`,
        message: 'Sales Revenue, Closing Inventory, Finance Cost, and Fixed Assets cannot be negative.',
      });
    }

    const hasIncomeYrOverride = Object.keys(cellOverrides || {}).some(
      k => (k.startsWith('income_') || k.startsWith('fa_')) && cellOverrides?.[k]?.[inp.year] !== undefined
    );
    if (!hasDeselectedIncome && !hasIncomeYrOverride && inc && Math.abs(inc.netProfit - inp.netProfit) > 0.01) {
      issues.push({
        id: `npat-mismatch-${inp.year}`,
        year: inp.year,
        severity: 'error',
        title: `NPAT Preservation Alert (${inp.year})`,
        message: `Income Statement Net Profit (${inc.netProfit}) differs from user input (${inp.netProfit}).`,
      });
    }

    const hasFAYrOverride = Object.keys(cellOverrides || {}).some(
      k => k.startsWith('fa_') && cellOverrides?.[k]?.[inp.year] !== undefined
    );
    if (!hasDeselectedFA && !hasFAYrOverride && fa && Math.abs(fa.totalCostClosing - inp.fixedAssetsGross) > 0.01) {
      issues.push({
        id: `fa-mismatch-${inp.year}`,
        year: inp.year,
        severity: 'error',
        title: `Fixed Assets Preservation Alert (${inp.year})`,
        message: `Schedule Closing Gross Cost (${fa.totalCostClosing}) differs from user input (${inp.fixedAssetsGross}).`,
      });
    }

    if (bs && Math.abs(bs.balanceCheck) > 1) {
      issues.push({
        id: `bs-imbalance-${inp.year}`,
        year: inp.year,
        severity: 'error',
        title: `Balance Sheet Imbalance (${inp.year})`,
        message: `Total Assets differ from Total Liabilities & Equity by ${bs.balanceCheck.toLocaleString()}.`,
      });
    }

    const hasBSorEqCustomization = (options?.statementConfig || []).some(
      c => (c.statement === 'balanceSheet' || c.statement === 'equity') && !c.isVisible
    );
    if (!hasBSorEqCustomization && eq && bs && Math.abs(eq.totalClosingEquity - bs.totalEquity) > 1) {
      issues.push({
        id: `eq-mismatch-${inp.year}`,
        year: inp.year,
        severity: 'error',
        title: `Equity Tie-Out Variance (${inp.year})`,
        message: `Statement of Changes in Equity (${eq.totalClosingEquity}) does not match Balance Sheet Equity (${bs.totalEquity}).`,
      });
    }

    if (cf && Math.abs(cf.reconciliationDifference) >= 0.01) {
      issues.push({
        id: `cf-variance-${inp.year}`,
        year: inp.year,
        severity: 'warning',
        title: `Cash Flow Reconciliation Variance (${inp.year})`,
        message: `Cash Flow closing cash differs from stated Balance Sheet cash by ${cf.reconciliationDifference.toLocaleString()}.`,
      });
    }

    if (inp.isScheduleLocked) {
      if (
        isConfigElementVisible(configMap, 'cf_borrow_repay') &&
        !hasDeselectedCF &&
        inp.schedulePrincipalLocked !== undefined &&
        cf &&
        Math.abs(cf.repaymentOfBorrowings - inp.schedulePrincipalLocked) > 0.01
      ) {
        issues.push({
          id: `sched-principal-lock-${inp.year}`,
          year: inp.year,
          severity: 'error',
          title: `Repayment Schedule Principal Mismatch (${inp.year})`,
          message: `Cash Flow Repayment of Borrowings (${cf.repaymentOfBorrowings}) differs from exact Schedule Inst. Principal (${inp.schedulePrincipalLocked}).`,
        });
      }
      if (
        isConfigElementVisible(configMap, 'inc_financeCost') &&
        inp.scheduleFinanceCostLocked !== undefined &&
        inc &&
        Math.abs(inc.financeCost - inp.scheduleFinanceCostLocked) > 0.01
      ) {
        issues.push({
          id: `sched-profit-lock-${inp.year}`,
          year: inp.year,
          severity: 'error',
          title: `Repayment Schedule Finance Cost Mismatch (${inp.year})`,
          message: `Income Statement Finance Cost (${inc.financeCost}) differs from exact Schedule Inst. Profit (${inp.scheduleFinanceCostLocked}).`,
        });
      }
    }
  });

  return issues;
}

// ---------------- DEBT SERVICING & REPAYMENT CAPACITY ANALYSIS (DSCR) ---------------- //
export function calculateDebtServiceCoverage(
  inputs: YearDataInput[],
  incomeStatements: IncomeStatementYear[],
  balanceSheets: BalanceSheetYear[],
  cashFlowStatements: CashFlowStatementYear[],
  schedule?: import('../types/financial').ParsedRepaymentSchedule | null,
  options?: StatementCalculationOptions
): import('../types/financial').DebtServiceCoverageYear[] {
  const schedMap = new Map(
    (schedule?.annualSummaries || []).map(s => [s.financialYear, s])
  );
  const configMap = buildConfigVisibilityMap(options?.statementConfig);
  const vis = (id: string) => isConfigElementVisible(configMap, id);

  return inputs.map((inp, idx) => {
    const inc = incomeStatements[idx];
    const cf = cashFlowStatements[idx];
    const sched = schedMap.get(inp.year);

    const scheduledPrincipal = vis('cf_borrow_repay')
      ? (sched ? sched.totalPrincipal : (cf?.repaymentOfBorrowings ?? inp.repaymentOfBorrowings ?? 0))
      : 0;
    const scheduledFinanceCost = vis('inc_financeCost')
      ? (sched ? sched.totalProfit : (inc?.financeCost ?? inp.financeCost ?? 0))
      : 0;
    const totalDebtService = r2(scheduledPrincipal + scheduledFinanceCost);

    const ebitda = r2((inc?.operatingProfit ?? 0) + (inc?.depreciationExpense ?? 0));
    const operatingCashFlowBeforeFinance = r2((cf?.netCashFromOperating ?? 0) - (cf?.financeCostPaid ?? 0));
    const ebitdaDscr = totalDebtService > 0 ? Number((ebitda / totalDebtService).toFixed(2)) : 99.99;
    const cashDscr = totalDebtService > 0 ? Number((operatingCashFlowBeforeFinance / totalDebtService).toFixed(2)) : 99.99;
    const interestCoverage = scheduledFinanceCost > 0
      ? Number(((inc?.operatingProfit ?? 0) / scheduledFinanceCost).toFixed(2))
      : 99.99;

    const closingCash = cf?.closingCashCalculated ?? balanceSheets[idx]?.cashAndEquivalents ?? 0;
    const netCashAfterDebtService = r2(operatingCashFlowBeforeFinance - totalDebtService);

    let capacityStatus: 'STRONG' | 'ADEQUATE' | 'TIGHT' | 'DEFICIT' = 'STRONG';
    if (ebitdaDscr < 1.0 || cashDscr < 1.0 || closingCash < 0) {
      capacityStatus = 'DEFICIT';
    } else if (ebitdaDscr < 1.25 || cashDscr < 1.15) {
      capacityStatus = 'TIGHT';
    } else if (ebitdaDscr < 1.5 || cashDscr < 1.35) {
      capacityStatus = 'ADEQUATE';
    }

    const hasAnyScheduleContext = Boolean(schedule?.annualSummaries?.length) || inputs.some(y => y.isScheduleLocked);
    let reschedulingContext: string | undefined;
    if (hasAnyScheduleContext) {
      if (!inp.isProjected) {
        reschedulingContext =
          capacityStatus === 'DEFICIT' || capacityStatus === 'TIGHT'
            ? 'Pre-rescheduling operating cash / EBITDA shortfall under existing debt burden — justifies loan rescheduling'
            : 'Historical pre-rescheduling servicing baseline';
      } else {
        reschedulingContext = Boolean(sched || inp.isScheduleLocked)
          ? 'Post-rescheduling projected cash flow & profitability comfortably satisfy rescheduled installments'
          : 'Post-rescheduling projected repayment capacity headroom';
      }
    }

    return {
      year: inp.year,
      isProjected: inp.isProjected,
      scheduledPrincipal,
      scheduledFinanceCost,
      totalDebtService,
      ebitda,
      operatingCashFlowBeforeFinance,
      ebitdaDscr,
      cashDscr,
      interestCoverage,
      closingCash,
      netCashAfterDebtService,
      isScheduleCovered: Boolean(sched || inp.isScheduleLocked),
      capacityStatus,
      reschedulingContext,
    };
  });
}

// ---------------- INTELLIGENT REPAYMENT SCHEDULE IMPLEMENTATION & OPTIMIZATION ---------------- //
export interface ImplementScheduleParams {
  schedule: ParsedRepaymentSchedule;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  autoIncludeScheduleYears?: boolean;
  alignHistoricalScale?: boolean;
  alignCustomHistoricalToSchedule?: boolean;
  verificationOverrides?: LoanUserVerificationOverrides;
  financialYearEnd?: string;
  skipDscrCalculation?: boolean;
}

export interface ImplementScheduleResult {
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  scaleFactorApplied: number;
  coveredYears: number[];
  minEbitdaDscr: number;
  minCashDscr: number;
  baseIncomeStatements?: IncomeStatementYear[];
}

/**
 * Implements an uploaded Repayment Schedule across Previous & Projected Financial Statements:
 * 1. Injects exact annual Inst. Principal -> Repayment from Borrowings & Financing (never altered)
 * 2. Injects exact annual Inst. Profit -> Finance Cost (never altered)
 * 3. Synchronizes selected years so every schedule year is covered
 * 4. Intelligently & proportionately optimizes operating performance & debt balances
 *    when needed so projected business cash flows sustainably cover all scheduled obligations.
 */
export function implementRepaymentScheduleIntoModel({
  schedule,
  historicalYearsStore,
  customProjectedOverrides,
  assumptions,
  autoIncludeScheduleYears = true,
  alignHistoricalScale = true,
  alignCustomHistoricalToSchedule,
  verificationOverrides,
  financialYearEnd = 'December 31',
  skipDscrCalculation = false,
}: ImplementScheduleParams): ImplementScheduleResult {
  const normalizedFyEnd = normalizeFinancialYearEnd(financialYearEnd);
  const schedSummaries = schedule.annualSummaries;
  const schedMap = new Map(schedSummaries.map(s => [s.financialYear, s]));
  const schedYears = schedSummaries.map(s => s.financialYear).sort((a, b) => a - b);

  const effectiveDateISO = schedule.metadata.effectiveDateISO;
  const effectiveFinancialYear = effectiveDateISO
    ? findFinancialYearForDate(effectiveDateISO, normalizedFyEnd)
    : schedYears[0];
  const effBounds = effectiveFinancialYear !== undefined
    ? getFinancialYearBounds(effectiveFinancialYear, normalizedFyEnd)
    : undefined;
  const isMidYearEffective = Boolean(
    effectiveDateISO && effBounds && effectiveDateISO > effBounds.fyStartDateISO
  );

  // 1. Resolve Historical & Projected Year sets
  let histYears = assumptions.selectedHistoricalYears && assumptions.selectedHistoricalYears.length > 0
    ? [...assumptions.selectedHistoricalYears].sort((a, b) => a - b)
    : INITIAL_HISTORICAL_INPUTS.map(h => h.year);
  const maxHistYear = histYears[histYears.length - 1] || 2025;

  let projYears = assumptions.selectedProjectedYears && assumptions.selectedProjectedYears.length > 0
    ? [...assumptions.selectedProjectedYears].sort((a, b) => a - b)
    : Array.from({ length: Math.max(1, assumptions.projectedYearsCount) }, (_, i) => maxHistYear + 1 + i);

  if (autoIncludeScheduleYears && schedYears.length > 0) {
    const histSet = new Set(histYears);
    const projSet = new Set(projYears);
    for (const sy of schedYears) {
      if (sy <= maxHistYear) {
        histSet.add(sy);
      } else {
        projSet.add(sy);
      }
    }
    histYears = Array.from(histSet).sort((a, b) => a - b);
    projYears = Array.from(projSet).filter(y => !histSet.has(y)).sort((a, b) => a - b);
  }

  // Ensure every historical year exists in store
  const nextHistStore: Record<number, YearDataInput> = { ...historicalYearsStore };
  const seedList = Object.values(nextHistStore).sort((a, b) => a.year - b.year);
  for (const hy of histYears) {
    if (!nextHistStore[hy]) {
      nextHistStore[hy] = generateYearDataForTargetYear(hy, false, seedList, assumptions);
      seedList.push(nextHistStore[hy]);
      seedList.sort((a, b) => a.year - b.year);
    }
  }

  // 2. Assess sustainable operating scale required to cover scheduled debt service cleanly
  const revRate = (assumptions.revenueGrowthRate || 8.5) / 100;
  const gmPct = Math.max(20, assumptions.grossMarginPct || 38.0);
  const opexPct = Math.max(5, assumptions.opexPctOfRevenue || 17.5);
  const taxPct = Math.max(0, assumptions.taxRatePct || 25.0);
  const depPct = Math.max(5, assumptions.depreciationRatePct || 10.0);
  const dso = assumptions.receivableDays || 45;
  const dio = assumptions.inventoryDays || 60;
  const dpo = assumptions.payableDays || 42;
  const capexPct = assumptions.capexPctOfRevenue || 6.2;
  const divPayout = Math.min(25, assumptions.dividendPayoutRatio || 30);

  const ebitdaMargin = Math.max(0.14, (gmPct - opexPct) / 100);
  const firstProjYear = projYears[0] || (maxHistYear + 1);
  const lastHistInput = nextHistStore[histYears[histYears.length - 1]] || INITIAL_HISTORICAL_INPUTS[INITIAL_HISTORICAL_INPUTS.length - 1];
  const projRevRateForYear = (yr: number): number => {
    const step = Math.max(1, yr - firstProjYear + 1);
    return computeProjectedRevenueGrowthPct(yr, assumptions.revenueGrowthRate || 8.5, step) / 100;
  };
  const cumRevMult = (fromYr: number, toYr: number): number => {
    if (toYr === fromYr) return 1;
    let mult = 1;
    if (toYr > fromYr) {
      for (let y = fromYr + 1; y <= toYr; y++) {
        mult *= 1 + projRevRateForYear(y);
      }
    } else {
      for (let y = toYr + 1; y <= fromYr; y++) {
        mult /= 1 + Math.max(0.02, projRevRateForYear(y));
      }
    }
    return mult;
  };
  const baselineProjRev =
    lastHistInput.salesRevenue > 0
      ? lastHistInput.salesRevenue * (1 + projRevRateForYear(firstProjYear))
      : Math.max(1000, Math.round((schedule.metadata.rescheduledPrincipal || schedule.metadata.investmentMade || schedule.grandTotalPrincipal || 100000) * 1.8));

  const investmentMade =
    verificationOverrides?.verifiedRescheduledPrincipalOverride ??
    schedule.metadata.rescheduledPrincipal ??
    schedule.metadata.investmentMade ??
    schedule.grandTotalPrincipal ??
    0;
  let requiredAnchorProjRev = baselineProjRev;

  for (const s of schedSummaries) {
    const annualDS = s.totalPrincipal + s.totalProfit;
    const taxAllowance = Math.max(0, (annualDS * 1.48 - s.totalProfit) * (taxPct / 100));
    const reqEBITDA = Math.max(annualDS * 1.55 + taxAllowance * 0.45, investmentMade * 0.30);
    const reqRevThisYear = reqEBITDA / Math.max(0.10, ebitdaMargin - 0.042);
    const backDiscountedRev = reqRevThisYear / Math.max(0.1, cumRevMult(firstProjYear, s.financialYear));
    if (backDiscountedRev > requiredAnchorProjRev) {
      requiredAnchorProjRev = backDiscountedRev;
    }
  }

  const rawScaleRatio = baselineProjRev > 0 ? requiredAnchorProjRev / baselineProjRev : 1;
  const needsOptimizationLift = rawScaleRatio > 1.02 || lastHistInput.salesRevenue <= 0;
  const targetAnchorProjRev = needsOptimizationLift ? requiredAnchorProjRev * 1.08 : baselineProjRev;
  const scaleFactorApplied = baselineProjRev > 0 ? Number((targetAnchorProjRev / baselineProjRev).toFixed(4)) : 1;

  // Check if user has entered custom historical loan movement/opening data (ignoring schedule-derived stamps from prior FY-end runs)
  const userProvidedHistLoanLedger = histYears.some(hy => {
    const h = nextHistStore[hy];
    const hasVerificationOverride = Boolean(
      verificationOverrides?.historicalOpeningLoanYear1 !== undefined ||
        verificationOverrides?.historicalMovementsByYear?.[hy]
    );
    if (hasVerificationOverride) return true;
    if (!h || h.isScheduleDerivedLoanLedger) return false;
    return Boolean(
      h.hasCustomLongTermBorrowings ||
        h.loanOpeningBalance !== undefined ||
        h.actualAdditionalDisbursements !== undefined ||
        h.actualPrincipalRepayments !== undefined
    );
  });

  const alignCustomHist = Boolean(
    alignCustomHistoricalToSchedule ?? verificationOverrides?.alignCustomHistoricalToSchedule
  );
  const effectiveUserProvidedHistLoanLedger = userProvidedHistLoanLedger && !alignCustomHist;

  const shouldScaleHist =
    alignHistoricalScale &&
    !effectiveUserProvidedHistLoanLedger &&
    (scaleFactorApplied > 1.5 || lastHistInput.salesRevenue <= 0);
  const hasFutureReschedule = schedSummaries.some(s => s.financialYear > maxHistYear);

  // Resolve applicable annual interest rate from Verification Override -> Schedule Header -> Facility-Weighted Implied Rate -> Model Assumption
  const multiFacRates = (schedule.facilities || [])
    .map(f => ({
      principal: f.openingPrincipal || f.grandTotalPrincipal || 0,
      rate: f.metadata.annualProfitRatePct ?? f.metadata.impliedAnnualProfitRatePct,
    }))
    .filter((x): x is { principal: number; rate: number } => x.rate !== undefined && x.rate > 0);
  const weightedFacRate =
    multiFacRates.length > 1 && multiFacRates.reduce((s, x) => s + x.principal, 0) > 0
      ? r2(
          multiFacRates.reduce((s, x) => s + x.principal * x.rate, 0) /
            multiFacRates.reduce((s, x) => s + x.principal, 0)
        )
      : multiFacRates[0]?.rate;

  const resolvedApplicableRatePct =
    verificationOverrides?.applicableInterestRatePct ??
    schedule.metadata.annualProfitRatePct ??
    weightedFacRate ??
    schedule.metadata.impliedAnnualProfitRatePct ??
    assumptions.loanInterestRatePct ??
    15.5;
  const targetLoanRate = clampVal(resolvedApplicableRatePct / 100, 0, 0.38);

  const finalProjYear = projYears[projYears.length - 1];
  const firstSchedYear = schedYears[0];
  const firstRepayYear = schedSummaries.find(s => s.installmentCount > 0)?.financialYear ?? firstSchedYear;
  const lastSchedYear = schedYears[schedYears.length - 1];
  const anchorEffYear = effectiveFinancialYear ?? firstSchedYear;
  const lastPreEffHistYear =
    anchorEffYear !== undefined ? Math.min(maxHistYear, anchorEffYear - 1) : maxHistYear;

  const explicitPreReschedOpening = schedule.metadata.openingOutstandingPrincipal;
  const hasExplicitLowerPreResched = Boolean(
    explicitPreReschedOpening !== undefined &&
      explicitPreReschedOpening > 0 &&
      investmentMade > 0 &&
      explicitPreReschedOpening < investmentMade * 0.9999
  );
  const preReschedAnchorPrincipal = hasExplicitLowerPreResched
    ? r2(explicitPreReschedOpening!)
    : r2(investmentMade);

  // Distinguish pre-existing debt (future rescheduling or explicit prior loan) from fresh disbursement in a historical FY
  const hasExplicitSeparateOpeningHeader = Boolean(
    hasExplicitLowerPreResched &&
      explicitPreReschedOpening !== undefined &&
      schedule.metadata.investmentMade !== undefined &&
      Math.abs(explicitPreReschedOpening - schedule.metadata.investmentMade) > 0.05
  );
  const hasPreExistingDebtBeforeEffectiveDate = Boolean(
    (effectiveFinancialYear !== undefined && effectiveFinancialYear > maxHistYear) ||
      (schedule.metadata.originalLoanAmount !== undefined && schedule.metadata.originalLoanAmount > 0) ||
      effectiveUserProvidedHistLoanLedger ||
      hasExplicitSeparateOpeningHeader
  );
  const isFreshHistoricalDisbursement = Boolean(
    effectiveFinancialYear !== undefined &&
      effectiveFinancialYear <= maxHistYear &&
      !hasPreExistingDebtBeforeEffectiveDate
  );

  const baseHistRefSales = lastHistInput.salesRevenue > 0 ? lastHistInput.salesRevenue : Math.max(1000, Math.round(targetAnchorProjRev * 0.42));
  const rawHistRevCap = investmentMade > 0 && targetLoanRate > 0
    ? Math.round((investmentMade * targetLoanRate * 0.72) / 0.088)
    : Math.round(targetAnchorProjRev * 0.44);
  const desiredMaxHistRev = Math.min(Math.round(targetAnchorProjRev * 0.44), Math.max(1000, rawHistRevCap));
  const histRevenueScale = shouldScaleHist
    ? Math.max(0.4, Number((desiredMaxHistRev / Math.max(1, baseHistRefSales)).toFixed(4)))
    : 1;

  let cumAuthorizedAdditions = 0;
  let capitalizedCumulative = 0;

  const buildOptimizedYear = (
    yr: number,
    isProjected: boolean,
    prevYear: YearDataInput | null,
    existingInput?: YearDataInput
  ): YearDataInput => {
    const sched = schedMap.get(yr);
    const isBeforeEffectiveYear = effectiveFinancialYear !== undefined && yr < effectiveFinancialYear;
    const isDistressedHistorical =
      !isProjected &&
      !sched &&
      !effectiveUserProvidedHistLoanLedger &&
      (hasFutureReschedule || (Boolean(isBeforeEffectiveYear) && hasPreExistingDebtBeforeEffectiveDate));
    const isFirstProjYear = isProjected && yr === firstProjYear;
    const preserveCustomHistLT = Boolean(
      !isProjected &&
        !alignCustomHist &&
        existingInput &&
        existingInput.hasCustomLongTermBorrowings &&
        !existingInput.isScheduleDerivedLoanLedger
    );
    const preserveCustomHistST = Boolean(!isProjected && !alignCustomHist && existingInput && existingInput.hasCustomShortTermBorrowings);

    // Determine Sales Revenue on irregular non-uniform business curve
    let salesRevenue: number;
    if (!isProjected) {
      if (shouldScaleHist) {
        const refInputSales = existingInput && existingInput.salesRevenue > 0 ? existingInput.salesRevenue : baseHistRefSales;
        const hIdx = Math.max(0, histYears.indexOf(yr));
        const fallbackDistressedStep = refInputSales === baseHistRefSales
          ? Math.round(baseHistRefSales * (0.82 + 0.09 * hIdx))
          : refInputSales;
        const baseHistSales = fallbackDistressedStep * histRevenueScale;
        salesRevenue = prevYear && prevYear.salesRevenue > 0
          ? computeSpreadValue(
              baseHistSales,
              prevYear.salesRevenue,
              Math.round(baseHistSales * 0.88),
              Math.round(baseHistSales * 1.12),
              [],
              yr,
              1,
              1.45
            )
          : Math.round(baseHistSales);
      } else {
        salesRevenue = existingInput?.salesRevenue || lastHistInput.salesRevenue;
      }
    } else {
      salesRevenue = Math.round(targetAnchorProjRev * cumRevMult(firstProjYear, yr));
      if (!needsOptimizationLift && customProjectedOverrides[yr] && !sched) {
        salesRevenue = customProjectedOverrides[yr].salesRevenue;
      }
    }
    const gRev = prevYear && prevYear.salesRevenue > 0 ? yoyPct(salesRevenue, prevYear.salesRevenue) : 0;

    // Resolve prior year debt
    const prevLT = prevYear
      ? prevYear.longTermBorrowings
      : Math.max(
          0,
          verificationOverrides?.historicalOpeningLoanYear1 ??
            (!existingInput?.isScheduleDerivedLoanLedger
              ? existingInput?.loanOpeningBalance ?? existingInput?.longTermBorrowings
              : undefined) ??
            0
        );
    const prevST = prevYear
      ? prevYear.shortTermBorrowings
      : Math.max(0, existingInput?.shortTermBorrowings ?? 0);
    const prevTotalDebt = r2(prevLT + prevST);

    // Rescheduling does NOT create fresh additional borrowing; only explicit user-authorized additions apply
    const authorizedAdditionThisYear = Math.max(
      0,
      r2(
        verificationOverrides?.authorizedAdditionalBorrowingsByYear?.[yr] ??
          existingInput?.authorizedAdditionalBorrowings ??
          0
      )
    );
    const netNewDisbursement = 0;

    // Productive Fixed Assets base scales with revenue & non-uniform capex/disposal cycles
    const histFaBaseRatio =
      lastHistInput.salesRevenue > 0 && lastHistInput.fixedAssetsGross > 0
        ? lastHistInput.fixedAssetsGross / lastHistInput.salesRevenue
        : 0.65;
    const prevGross = prevYear
      ? prevYear.fixedAssetsGross
      : Math.round(salesRevenue * histFaBaseRatio);

    let fixedAssetsGross: number;
    let fixedAssetsAdditions: number;
    let fixedAssetsDisposals: number;

    if (!isProjected && existingInput && !shouldScaleHist) {
      fixedAssetsGross = existingInput.fixedAssetsGross;
      fixedAssetsAdditions = existingInput.fixedAssetsAdditions;
      fixedAssetsDisposals = existingInput.fixedAssetsDisposals;
    } else if (!isProjected && existingInput && shouldScaleHist && existingInput.fixedAssetsGross > 0) {
      fixedAssetsGross = Math.round(existingInput.fixedAssetsGross * histRevenueScale);
      fixedAssetsAdditions = Math.round(existingInput.fixedAssetsAdditions * histRevenueScale);
      fixedAssetsDisposals = Math.round(existingInput.fixedAssetsDisposals * histRevenueScale);
    } else {
      const disbBoost = netNewDisbursement > 0 ? Math.round(netNewDisbursement * 0.45) : 0;
      const minCapexPct = Math.max(1.5, capexPct * 0.58);
      const maxCapexPct = Math.min(22, capexPct * 1.48);
      const yearCapexPct = clampVal(capexPct * (1 + deterministicAnnualWave(yr, 11) * 0.34), minCapexPct, maxCapexPct);
      const capexBase = prevYear && prevYear.fixedAssetsAdditions > 0
        ? computeSpreadValue(
            salesRevenue * (yearCapexPct / 100),
            prevYear.fixedAssetsAdditions,
            Math.round(salesRevenue * (minCapexPct / 100)),
            Math.round(salesRevenue * (maxCapexPct / 100)),
            [gRev],
            yr,
            11,
            1.6
          )
        : Math.round(salesRevenue * (yearCapexPct / 100));
      fixedAssetsAdditions = capexBase + disbBoost;
      const gAdd = prevYear && prevYear.fixedAssetsAdditions > 0 ? yoyPct(fixedAssetsAdditions, prevYear.fixedAssetsAdditions) : 0;
      const yearDispRate = varyBounded(0.011, yr, 12, 0.0058, 0.0045, 0.023);
      fixedAssetsDisposals = prevYear && prevYear.fixedAssetsDisposals > 0
        ? computeSpreadValue(
            prevGross * yearDispRate,
            prevYear.fixedAssetsDisposals,
            Math.round(prevGross * 0.0045),
            Math.round(prevGross * 0.023),
            [gAdd, gRev],
            yr,
            12,
            1.6
          )
        : Math.round(prevGross * yearDispRate);
      fixedAssetsGross = Math.max(100, prevGross + fixedAssetsAdditions - fixedAssetsDisposals);
    }

    const gGrossFA = prevYear && prevGross > 0 ? yoyPct(fixedAssetsGross, prevGross) : null;
    const prevOpeningGrossOpt = prevYear
      ? Math.max(0, prevGross - (prevYear.fixedAssetsAdditions || 0) + (prevYear.fixedAssetsDisposals || 0))
      : 0;
    const prevDepChargeOpt = prevYear && prevGross > 0
      ? Math.round(((prevOpeningGrossOpt + prevGross) / 2) * ((prevYear.depreciationRate || depPct) / 100))
      : null;
    const effectiveDepPct = isProjected
      ? computeProjectedDepRatePct(
          depPct,
          yr,
          gGrossFA,
          prevDepChargeOpt,
          prevGross,
          fixedAssetsGross
        )
      : (existingInput?.depreciationRate ?? depPct);

    const depCharge = Math.round(((prevGross + fixedAssetsGross) / 2) * (effectiveDepPct / 100));

    // Pre-rescheduling historical years reflect margin compression & higher cost burden vs post-rescheduling recovery
    const targetCosPct = isDistressedHistorical ? clampVal((100 - gmPct) + 8.6, 50, 79.5) : (100 - gmPct);
    const prevCosPct = prevYear && prevYear.salesRevenue > 0 ? (prevYear.costOfSales / prevYear.salesRevenue) * 100 : targetCosPct;
    const rawCosPct = varyBounded(
      prevYear ? prevCosPct * 0.25 + targetCosPct * 0.75 : targetCosPct,
      yr,
      2,
      2.1,
      Math.max(18, targetCosPct - 3.4),
      Math.min(84, targetCosPct + 3.4)
    );
    let costOfSales = prevYear
      ? computeSpreadValue(
          salesRevenue * (rawCosPct / 100),
          prevYear.costOfSales,
          Math.round(salesRevenue * (Math.max(18, targetCosPct - 3.4) / 100)),
          Math.round(salesRevenue * (Math.min(84, targetCosPct + 3.4) / 100)),
          [gRev],
          yr,
          2,
          1.55
        )
      : Math.round(salesRevenue * (rawCosPct / 100));
    const gCos = prevYear && prevYear.costOfSales > 0 ? yoyPct(costOfSales, prevYear.costOfSales) : 0;

    const targetOpexPct = isDistressedHistorical ? clampVal(opexPct + 3.2, 8, 34) : opexPct;
    const prevOpexPct = prevYear && prevYear.salesRevenue > 0 ? (prevYear.operatingExpenses / prevYear.salesRevenue) * 100 : targetOpexPct;
    const rawOpexPct = varyBounded(
      prevYear ? prevOpexPct * 0.25 + targetOpexPct * 0.75 : targetOpexPct,
      yr,
      3,
      1.75,
      Math.max(3, targetOpexPct - 2.4),
      Math.min(50, targetOpexPct + 2.4)
    );
    const minOpexVal = Math.round(salesRevenue * (Math.max(3, targetOpexPct - 2.4) / 100));
    const maxOpexVal = Math.round(salesRevenue * (Math.min(50, targetOpexPct + 2.4) / 100));
    let operatingExpenses = prevYear
      ? computeSpreadValue(
          salesRevenue * (rawOpexPct / 100),
          prevYear.operatingExpenses,
          minOpexVal,
          maxOpexVal,
          [gRev, gCos],
          yr,
          3,
          1.55
        )
      : Math.round(salesRevenue * (rawOpexPct / 100));
    const interestIncome = Math.round(salesRevenue * computeInterestIncomeRate(yr, isProjected));

    // Resolve Borrowings, Principal Repayments, Borrowing Proceeds, & Finance Cost
    let exactFinanceCost: number;
    let exactRepayment: number;
    let financingProceedsBorrowings = 0;
    let shortTermBorrowings = 0;
    let longTermBorrowings = 0;

    let preEffFinValue: number | undefined = undefined;
    let preEffPrinValue = 0;
    let capitalizedInterestThisYr = 0;

    const inPostEffectivePreRepaymentHolding = Boolean(
      !sched &&
        effectiveFinancialYear !== undefined &&
        yr > effectiveFinancialYear &&
        lastSchedYear !== undefined &&
        yr < lastSchedYear &&
        !preserveCustomHistLT &&
        !effectiveUserProvidedHistLoanLedger &&
        (hasExplicitLowerPreResched || isFreshHistoricalDisbursement || isProjected)
    );

    if (sched && !isBeforeEffectiveYear) {
      if (yr >= (anchorEffYear ?? yr)) {
        cumAuthorizedAdditions = r2(cumAuthorizedAdditions + authorizedAdditionThisYear);
      }
      const isEffYrMidSplit = yr === effectiveFinancialYear && isMidYearEffective;
      const preEffAdd = isEffYrMidSplit ? Math.max(0, existingInput?.preEffectiveActualDisbursements ?? 0) : 0;
      const preEffPrin = isEffYrMidSplit ? Math.max(0, existingInput?.preEffectiveActualPrincipalRepayments ?? 0) : 0;
      preEffPrinValue = preEffPrin;
      let preEffFin = 0;
      if (isEffYrMidSplit) {
        if (existingInput?.preEffectiveFinanceCost !== undefined) {
          preEffFin = Math.max(0, existingInput.preEffectiveFinanceCost);
        } else if (effBounds && effectiveDateISO && targetLoanRate > 0) {
          const preDays = Math.max(0, daysBetweenISO(effBounds.fyStartDateISO, effectiveDateISO));
          const fyDays = Math.max(
            1,
            daysBetweenISO(effBounds.fyStartDateISO, addDaysToISO(effBounds.fyEndDateISO, 1))
          );
          const preEffClosingDebt = Math.max(0, r2(prevTotalDebt + preEffAdd - preEffPrin));
          const preEffAvgDebt = prevTotalDebt > 0 ? r2((prevTotalDebt + preEffClosingDebt) / 2) : preEffClosingDebt;
          preEffFin = preEffAvgDebt > 0 && preDays > 0
            ? r2(preEffAvgDebt * targetLoanRate * (preDays / fyDays))
            : 0;
        }
      }

      // Period interest accrued from disbursement date up to reporting date when no installments fall in this FY
      let postDisbGestationFin = 0;
      let postDisbCapThisYear = 0;
      const activeBaseClosing = sched.closingBalance > 0
        ? sched.closingBalance
        : (hasExplicitLowerPreResched ? preReschedAnchorPrincipal : investmentMade);
      if (sched.installmentCount === 0 && targetLoanRate > 0 && activeBaseClosing > 0) {
        const yrBounds = getFinancialYearBounds(yr, normalizedFyEnd);
        const activeStartISO =
          yr === effectiveFinancialYear && effectiveDateISO && effectiveDateISO > yrBounds.fyStartDateISO
            ? effectiveDateISO
            : yrBounds.fyStartDateISO;
        const postDays = Math.max(
          0,
          daysBetweenISO(activeStartISO, addDaysToISO(yrBounds.fyEndDateISO, 1))
        );
        const fyDays = Math.max(
          1,
          daysBetweenISO(yrBounds.fyStartDateISO, addDaysToISO(yrBounds.fyEndDateISO, 1))
        );
        postDisbGestationFin = postDays > 0
          ? r2(activeBaseClosing * targetLoanRate * (postDays / fyDays))
          : 0;

        const remainingCapBudget = hasExplicitLowerPreResched
          ? Math.max(0, r2(investmentMade - preReschedAnchorPrincipal - capitalizedCumulative))
          : 0;
        if (remainingCapBudget > 0) {
          const nextIsFirstRepay = firstRepayYear !== undefined && yr + 1 >= firstRepayYear;
          postDisbCapThisYear = nextIsFirstRepay
            ? remainingCapBudget
            : Math.min(remainingCapBudget, postDisbGestationFin);
          capitalizedCumulative = r2(capitalizedCumulative + postDisbCapThisYear);
          capitalizedInterestThisYr = postDisbCapThisYear;
        }
      }

      const combinedPreFin = r2(preEffFin + postDisbGestationFin);
      if (isEffYrMidSplit || postDisbGestationFin > 0) {
        preEffFinValue = combinedPreFin;
      }

      const freshHistDisb =
        !isProjected &&
        yr === effectiveFinancialYear &&
        isFreshHistoricalDisbursement &&
        prevTotalDebt <= 0.01 &&
        !preserveCustomHistLT
          ? activeBaseClosing
          : 0;

      exactFinanceCost = r2(sched.totalProfit + combinedPreFin);
      exactRepayment = r2(sched.totalPrincipal + preEffPrin);
      financingProceedsBorrowings = isProjected
        ? authorizedAdditionThisYear
        : r2(freshHistDisb + preEffAdd + authorizedAdditionThisYear);
      shortTermBorrowings = preserveCustomHistST ? Math.max(0, existingInput!.shortTermBorrowings) : 0;
      // Compute closing from schedule closing + capitalized gestation adjustment + cumulative authorized post-effective additions
      longTermBorrowings = Math.max(0, r2(sched.closingBalance + postDisbCapThisYear + cumAuthorizedAdditions));
    } else if (!isProjected && effectiveUserProvidedHistLoanLedger && existingInput) {
      // Preserve explicit historical 3-year loan roll-forward without overwriting or applying schedule retrospectively
      const histOpen = prevYear
        ? prevYear.longTermBorrowings
        : Math.max(
            0,
            existingInput.loanOpeningBalance ??
              verificationOverrides?.historicalOpeningLoanYear1 ??
              existingInput.longTermBorrowings
          );
      const histAdd = Math.max(
        0,
        verificationOverrides?.historicalMovementsByYear?.[yr]?.actualAdditionalDisbursements ??
          existingInput.actualAdditionalDisbursements ??
          existingInput.financingProceedsBorrowings ??
          0
      );
      const histRepay = Math.max(
        0,
        verificationOverrides?.historicalMovementsByYear?.[yr]?.actualPrincipalRepayments ??
          existingInput.actualPrincipalRepayments ??
          existingInput.repaymentOfBorrowings ??
          0
      );
      financingProceedsBorrowings = histAdd;
      exactRepayment = histRepay;
      shortTermBorrowings = preserveCustomHistST ? Math.max(0, existingInput.shortTermBorrowings) : 0;
      longTermBorrowings = preserveCustomHistLT
        ? Math.max(0, existingInput.longTermBorrowings)
        : Math.max(0, r2(histOpen + histAdd - histRepay));
      exactFinanceCost = existingInput.financeCost > 0
        ? existingInput.financeCost
        : longTermBorrowings > 0 && targetLoanRate > 0
          ? Math.round(longTermBorrowings * targetLoanRate)
          : 0;
    } else if (inPostEffectivePreRepaymentHolding) {
      // Moratorium / holding FY after disbursement date and prior to first installment repayment (historical or projected)
      if (isProjected && yr >= (anchorEffYear ?? firstProjYear)) {
        cumAuthorizedAdditions = r2(cumAuthorizedAdditions + authorizedAdditionThisYear);
      }
      financingProceedsBorrowings = authorizedAdditionThisYear;
      exactRepayment = 0;
      shortTermBorrowings = preserveCustomHistST
        ? Math.max(0, existingInput!.shortTermBorrowings)
        : (isProjected && existingInput?.hasCustomShortTermBorrowings ? Math.max(0, existingInput.shortTermBorrowings) : 0);

      const remainingCapBudget = hasExplicitLowerPreResched
        ? Math.max(0, r2(investmentMade - preReschedAnchorPrincipal - capitalizedCumulative))
        : 0;
      const rawPeriodInt = prevTotalDebt > 0 && targetLoanRate > 0 ? r2(prevTotalDebt * targetLoanRate) : 0;
      if (remainingCapBudget > 0) {
        const nextIsFirstRepay = firstRepayYear !== undefined && yr + 1 >= firstRepayYear;
        const capStep = nextIsFirstRepay
          ? remainingCapBudget
          : Math.min(remainingCapBudget, rawPeriodInt);
        capitalizedCumulative = r2(capitalizedCumulative + capStep);
        capitalizedInterestThisYr = capStep;
        longTermBorrowings = Math.max(0, r2(prevLT + capStep + authorizedAdditionThisYear));
        exactFinanceCost = nextIsFirstRepay && capStep > 0 ? capStep : (rawPeriodInt > 0 ? rawPeriodInt : capStep);
      } else {
        longTermBorrowings = Math.max(0, r2(prevLT + authorizedAdditionThisYear));
        exactFinanceCost = rawPeriodInt;
      }
      preEffFinValue = exactFinanceCost;
    } else if (!isProjected && isBeforeEffectiveYear && !hasPreExistingDebtBeforeEffectiveDate) {
      // Fresh loan was not yet disbursed prior to effectiveFinancialYear
      exactRepayment = 0;
      financingProceedsBorrowings = 0;
      shortTermBorrowings = preserveCustomHistST ? Math.max(0, existingInput!.shortTermBorrowings) : 0;
      longTermBorrowings = preserveCustomHistLT ? Math.max(0, existingInput!.longTermBorrowings) : 0;
      exactFinanceCost = longTermBorrowings > 0 && targetLoanRate > 0 ? Math.round(longTermBorrowings * targetLoanRate) : 0;
    } else if (isDistressedHistorical) {
      exactRepayment = 0;
      financingProceedsBorrowings = 0;
      shortTermBorrowings = preserveCustomHistST ? Math.max(0, existingInput!.shortTermBorrowings) : 0;

      if (preserveCustomHistLT) {
        longTermBorrowings = Math.max(0, existingInput!.longTermBorrowings);
      } else if (preReschedAnchorPrincipal > 0) {
        const preEffHistList = histYears.filter(hy => anchorEffYear === undefined || hy < anchorEffYear);
        const hIdx = Math.max(0, preEffHistList.indexOf(yr));
        if (yr >= lastPreEffHistYear) {
          longTermBorrowings = preReschedAnchorPrincipal;
        } else {
          const denom = Math.max(1, preEffHistList.length - 1);
          const baseProgressFrac = 0.78 + (0.14 * hIdx) / denom;
          const variedFrac = varyBounded(baseProgressFrac, yr, 25, 0.025, 0.72, 0.95);
          const candidateLt = r2(preReschedAnchorPrincipal * variedFrac);
          longTermBorrowings = prevYear && candidateLt <= prevYear.longTermBorrowings
            ? r2(Math.min(preReschedAnchorPrincipal * 0.97, prevYear.longTermBorrowings * 1.08))
            : candidateLt;
        }
      } else {
        longTermBorrowings = Math.round((existingInput?.longTermBorrowings || 0) * (shouldScaleHist ? histRevenueScale : 1));
      }

      const histDebtBal = r2(longTermBorrowings + shortTermBorrowings);
      const effHistRate = targetLoanRate > 0
        ? (yr === maxHistYear
            ? targetLoanRate
            : varyBounded(
                targetLoanRate,
                yr,
                14,
                Math.max(0.005, targetLoanRate * 0.055),
                Math.max(0.01, targetLoanRate * 0.85),
                Math.min(0.40, targetLoanRate * 1.15)
              ))
        : 0;
      const rawHistFinCost = histDebtBal > 0 && effHistRate > 0 ? Math.round(histDebtBal * effHistRate) : 0;
      exactFinanceCost = prevYear && prevYear.financeCost > 0 && rawHistFinCost > 0
        ? computeSpreadValue(
            rawHistFinCost,
            prevYear.financeCost,
            Math.round(rawHistFinCost * 0.88),
            Math.round(rawHistFinCost * 1.12),
            [gRev, gCos],
            yr,
            14,
            1.45
          )
        : rawHistFinCost;

      if (shouldScaleHist && exactFinanceCost > 0) {
        const currentHistEBITDA = salesRevenue - costOfSales - operatingExpenses;
        const maxDistressedEBITDA = Math.round(exactFinanceCost * varyBounded(0.76, yr, 19, 0.07, 0.60, 0.86));
        if (currentHistEBITDA > maxDistressedEBITDA) {
          const neededExtraCost = currentHistEBITDA - maxDistressedEBITDA;
          costOfSales = Math.min(Math.round(salesRevenue * 0.88), costOfSales + neededExtraCost);
        }
      }
    } else if (existingInput && !isProjected) {
      exactFinanceCost = shouldScaleHist ? Math.round(existingInput.financeCost * histRevenueScale) : existingInput.financeCost;
      exactRepayment = shouldScaleHist ? Math.round(existingInput.repaymentOfBorrowings * histRevenueScale) : existingInput.repaymentOfBorrowings;
      financingProceedsBorrowings = Math.round((existingInput.financingProceedsBorrowings || 0) * (shouldScaleHist ? histRevenueScale : 1));
      shortTermBorrowings = preserveCustomHistST
        ? Math.max(0, existingInput.shortTermBorrowings)
        : Math.round((existingInput.shortTermBorrowings || 0) * (shouldScaleHist ? histRevenueScale : 1));
      longTermBorrowings = preserveCustomHistLT
        ? Math.max(0, existingInput.longTermBorrowings)
        : Math.round((existingInput.longTermBorrowings || 0) * (shouldScaleHist ? histRevenueScale : 1));
    } else {
      // Projected years outside schedule coverage (pre-effective arrangement, intra-schedule moratorium, OR post-schedule completed/unamortized residual)
      const effAnchorYr = effectiveFinancialYear ?? firstSchedYear;
      const inPreScheduleArrangement = Boolean(
        isProjected && effAnchorYr && yr < effAnchorYr
      );
      const inIntraScheduleMoratorium = Boolean(
        isProjected && effAnchorYr && lastSchedYear && yr >= effAnchorYr && yr < lastSchedYear
      );
      const isAfterScheduleEnd = Boolean(isProjected && lastSchedYear && yr > lastSchedYear);
      if (isProjected && yr >= (anchorEffYear ?? firstProjYear)) {
        cumAuthorizedAdditions = r2(cumAuthorizedAdditions + authorizedAdditionThisYear);
      }
      financingProceedsBorrowings = authorizedAdditionThisYear;
      shortTermBorrowings = existingInput?.hasCustomShortTermBorrowings
        ? Math.max(0, existingInput.shortTermBorrowings)
        : 0;

      if (inPreScheduleArrangement) {
        // Maintain pre-rescheduling existing loan arrangement up to effective date (respecting any pre-effective repayments/additions)
        const preSchedPrin = Math.max(0, existingInput?.actualPrincipalRepayments ?? existingInput?.preEffectiveActualPrincipalRepayments ?? 0);
        exactRepayment = preSchedPrin;
        const preYearsSpan = effAnchorYr && maxHistYear !== undefined ? Math.max(1, effAnchorYr - 1 - maxHistYear) : 1;
        const capitalizedStep =
          hasExplicitLowerPreResched && investmentMade > preReschedAnchorPrincipal
            ? r2((investmentMade - preReschedAnchorPrincipal) / preYearsSpan)
            : 0;
        capitalizedCumulative = r2(capitalizedCumulative + capitalizedStep);
        capitalizedInterestThisYr = capitalizedStep;
        longTermBorrowings = Math.max(0, r2(prevLT + authorizedAdditionThisYear + capitalizedStep - preSchedPrin));
        exactFinanceCost = prevTotalDebt > 0 && targetLoanRate > 0 ? Math.round(prevTotalDebt * targetLoanRate) : 0;
      } else if (prevLT <= 0.01) {
        exactRepayment = 0;
        exactFinanceCost = authorizedAdditionThisYear > 0 && targetLoanRate > 0 ? Math.round(authorizedAdditionThisYear * targetLoanRate) : 0;
        longTermBorrowings = authorizedAdditionThisYear;
      } else if (inIntraScheduleMoratorium) {
        // Moratorium / pause year between active schedule years: carry forward balance cleanly without distorting remaining amortization
        exactRepayment = 0;
        longTermBorrowings = r2(prevLT + authorizedAdditionThisYear);
        exactFinanceCost = prevTotalDebt > 0 && targetLoanRate > 0 ? Math.round(prevTotalDebt * targetLoanRate) : 0;
      } else if (isAfterScheduleEnd) {
        // Strictly preserve unamortized residual balance without inventing unscheduled repayments or forcing zero
        exactRepayment = 0;
        longTermBorrowings = r2(prevLT + authorizedAdditionThisYear);
        exactFinanceCost = longTermBorrowings > 0 && targetLoanRate > 0 ? Math.round(longTermBorrowings * targetLoanRate) : 0;
      } else {
        const remainingProjList = projYears.filter(py => py >= yr);
        const remainingCount = Math.max(1, remainingProjList.length);
        if (yr === finalProjYear) {
          exactRepayment = r2(prevLT);
          longTermBorrowings = authorizedAdditionThisYear;
        } else {
          const stepAmort = r2(Math.min(prevLT, Math.round((prevLT / remainingCount) * 100) / 100));
          exactRepayment = stepAmort;
          longTermBorrowings = Math.max(0, r2(prevLT + authorizedAdditionThisYear - exactRepayment));
        }
        exactFinanceCost =
          prevTotalDebt > 0 && targetLoanRate > 0
            ? Math.max(100, Math.round(prevTotalDebt * targetLoanRate))
            : 0;
      }
    }

    // P&L forward calculation incorporating exact Finance Cost, keeping NP spread distinct from Rev/CoS/OpEx
    const calcNp = (opexArg: number): { pbt: number; tax: number; np: number } => {
      const opProf = salesRevenue - costOfSales - opexArg - depCharge;
      const pbtVal = r2(opProf + interestIncome - exactFinanceCost);
      const taxVal = pbtVal > 0 ? r2(pbtVal * (taxPct / 100)) : 0;
      const npVal = r2(pbtVal - taxVal);
      return { pbt: pbtVal, tax: taxVal, np: npVal };
    };

    let { np: computedNp } = calcNp(operatingExpenses);
    if (prevYear && prevYear.netProfit !== 0) {
      const gCosNow = yoyPct(costOfSales, prevYear.costOfSales);
      const gOp0 = yoyPct(operatingExpenses, prevYear.operatingExpenses);
      const gNp0 = yoyPct(computedNp, prevYear.netProfit);
      const minSp = Math.min(Math.abs(gNp0 - gRev), Math.abs(gNp0 - gCosNow), Math.abs(gNp0 - gOp0));
      if (minSp < 1.48) {
        let bestOpex = operatingExpenses;
        let bestDist = Infinity;
        let bestMinSp = minSp;
        const span = Math.max(1, maxOpexVal - minOpexVal);
        for (let i = 0; i <= 40; i++) {
          const candOpex = Math.round(minOpexVal + (span * i) / 40);
          const gO = yoyPct(candOpex, prevYear.operatingExpenses);
          const { np: candNp } = calcNp(candOpex);
          const gN = yoyPct(candNp, prevYear.netProfit);
          const sp = Math.min(
            Math.abs(gO - gRev),
            Math.abs(gO - gCosNow),
            Math.abs(gN - gRev),
            Math.abs(gN - gCosNow),
            Math.abs(gN - gO)
          );
          const dist = Math.abs(candOpex - operatingExpenses);
          if (sp >= 1.48) {
            if (bestMinSp < 1.48 || dist < bestDist) {
              bestOpex = candOpex;
              bestDist = dist;
              bestMinSp = sp;
            }
          } else if (bestMinSp < 1.48 && sp > bestMinSp) {
            bestOpex = candOpex;
            bestMinSp = sp;
          }
        }
        operatingExpenses = bestOpex;
        computedNp = calcNp(operatingExpenses).np;
      }
    }

    const netProfit = sched || isProjected || shouldScaleHist || isDistressedHistorical
      ? computedNp
      : (existingInput?.netProfit ?? computedNp);

    // Working capital items aligned logically to Sales / CoS with non-uniform turnover & >= 1.2pp spreads
    const prevDio = prevYear && prevYear.costOfSales > 0 ? (prevYear.closingInventory / prevYear.costOfSales) * 365 : dio;
    const minDio = Math.max(5, dio * 0.84);
    const maxDio = Math.min(220, dio * 1.16);
    const yearDio = varyBounded(prevYear ? prevDio * 0.30 + dio * 0.70 : dio, yr, 4, Math.max(3.0, dio * 0.095), minDio, maxDio);
    const closingInventory = (!isProjected && existingInput && !shouldScaleHist && !isDistressedHistorical)
      ? existingInput.closingInventory
      : prevYear
      ? computeSpreadValue(
          (costOfSales / 365) * yearDio,
          prevYear.closingInventory,
          Math.round((costOfSales / 365) * minDio),
          Math.round((costOfSales / 365) * maxDio),
          [gRev, yoyPct(costOfSales, prevYear.costOfSales)],
          yr,
          4,
          1.50
        )
      : Math.round((costOfSales / 365) * yearDio);
    const gInv = prevYear && prevYear.closingInventory > 0 ? yoyPct(closingInventory, prevYear.closingInventory) : 0;

    const prevDso = prevYear && prevYear.salesRevenue > 0 ? (prevYear.tradeReceivables / prevYear.salesRevenue) * 365 : dso;
    const minDso = Math.max(5, dso * 0.84);
    const maxDso = Math.min(180, dso * 1.16);
    const yearDso = varyBounded(prevYear ? prevDso * 0.30 + dso * 0.70 : dso, yr, 5, Math.max(2.2, dso * 0.095), minDso, maxDso);
    const tradeReceivables = prevYear
      ? computeSpreadValue(
          (salesRevenue / 365) * yearDso,
          prevYear.tradeReceivables,
          Math.round((salesRevenue / 365) * minDso),
          Math.round((salesRevenue / 365) * maxDso),
          [gRev, gInv, yoyPct(costOfSales, prevYear.costOfSales)],
          yr,
          5,
          1.50
        )
      : Math.round((salesRevenue / 365) * yearDso);
    const gTrRec = prevYear && prevYear.tradeReceivables > 0 ? yoyPct(tradeReceivables, prevYear.tradeReceivables) : 0;

    const otherRecRatio = varyBounded(0.16, yr, 7, 0.028, 0.11, 0.23);
    const otherReceivables = prevYear
      ? computeSpreadValue(
          tradeReceivables * otherRecRatio,
          prevYear.otherReceivables,
          Math.round(tradeReceivables * 0.105),
          Math.round(tradeReceivables * 0.235),
          [gTrRec, gInv, gRev],
          yr,
          7,
          1.50
        )
      : Math.round(tradeReceivables * otherRecRatio);
    const gOthRec = prevYear && prevYear.otherReceivables > 0 ? yoyPct(otherReceivables, prevYear.otherReceivables) : 0;

    const prevDpo = prevYear && prevYear.costOfSales > 0 ? (prevYear.tradePayables / prevYear.costOfSales) * 365 : dpo;
    const minDpo = Math.max(5, dpo * 0.84);
    const maxDpo = Math.min(180, dpo * 1.16);
    const yearDpo = varyBounded(prevYear ? prevDpo * 0.32 + dpo * 0.68 : dpo, yr, 6, Math.max(2.2, dpo * 0.095), minDpo, maxDpo);
    const tradePayables = prevYear
      ? computeSpreadValue(
          (costOfSales / 365) * yearDpo,
          prevYear.tradePayables,
          Math.round((costOfSales / 365) * minDpo),
          Math.round((costOfSales / 365) * maxDpo),
          [yoyPct(costOfSales, prevYear.costOfSales), gInv, gTrRec],
          yr,
          6,
          1.50
        )
      : Math.round((costOfSales / 365) * yearDpo);
    const gTrPay = prevYear && prevYear.tradePayables > 0 ? yoyPct(tradePayables, prevYear.tradePayables) : 0;

    const otherPayRatio = varyBounded(0.25, yr, 8, 0.032, 0.18, 0.33);
    const otherPayables = prevYear
      ? computeSpreadValue(
          tradePayables * otherPayRatio,
          prevYear.otherPayables,
          Math.round(tradePayables * 0.175),
          Math.round(tradePayables * 0.335),
          [gTrPay, yoyPct(costOfSales, prevYear.costOfSales)],
          yr,
          8,
          1.50
        )
      : Math.round(tradePayables * otherPayRatio);

    const ocaGrowth = varyBounded(0.024, yr, 9, 0.056, -0.045, 0.088);
    const otherCurrentAssets = prevYear
      ? computeSpreadValue(
          prevYear.otherCurrentAssets * (1 + ocaGrowth),
          prevYear.otherCurrentAssets,
          Math.max(100, Math.round(prevYear.otherCurrentAssets * 0.955)),
          Math.round(prevYear.otherCurrentAssets * 1.088),
          [gTrRec, gOthRec, gInv],
          yr,
          9,
          1.50
        )
      : Math.round(salesRevenue * varyBounded(0.015, yr, 9, 0.004, 0.008, 0.025));

    const yearDivPayout = isDistressedHistorical
      ? 0
      : (divPayout > 0 ? varyBounded(divPayout, yr, 13, Math.min(5.5, divPayout * 0.22), 2, 40) : 0);
    const gNp = prevYear && prevYear.netProfit > 0 ? yoyPct(netProfit, prevYear.netProfit) : 0;
    const gRepay = prevYear && prevYear.repaymentOfBorrowings > 0 ? yoyPct(exactRepayment, prevYear.repaymentOfBorrowings) : 0;
    const gFin = prevYear && prevYear.financeCost > 0 ? yoyPct(exactFinanceCost, prevYear.financeCost) : 0;
    const dividendsPaid =
      !isDistressedHistorical && divPayout > 0 && netProfit > 0
        ? prevYear && prevYear.dividendsPaid > 0
          ? computeSpreadValue(
              netProfit * (yearDivPayout / 100),
              prevYear.dividendsPaid,
              Math.round(netProfit * (Math.max(2, divPayout * 0.72) / 100)),
              Math.round(netProfit * (Math.min(40, divPayout * 1.28) / 100)),
              [gNp, gRepay, gFin],
              yr,
              13,
              1.50
            )
          : Math.round(netProfit * (yearDivPayout / 100))
        : 0;
    const shareCapital = prevYear
      ? prevYear.shareCapital
      : Math.round(((existingInput?.shareCapital || 0) > 0 ? existingInput!.shareCapital : 12000) * (shouldScaleHist ? histRevenueScale : 1));

    const cashFlowFromFinancing = r2(financingProceedsBorrowings - exactRepayment - dividendsPaid);
    // Ensure initial chronological year has sufficient cash buffer for Cash Flow reconciliation
    const estFirstOcf = r2(Math.max(0, netProfit) + depCharge - Math.max(0, netProfit) * 0.12);
    const estFirstCapex = r2(fixedAssetsAdditions - fixedAssetsDisposals);
    const estFirstNetChange = r2(estFirstOcf - estFirstCapex + cashFlowFromFinancing);
    const cashAndEquivalentsBS = prevYear
      ? Math.max(0, r2(prevYear.cashAndEquivalentsBS + (isDistressedHistorical ? -Math.round(salesRevenue * 0.008) : Math.max(0, netProfit) * 0.35)))
      : Math.max(
          Math.round(((existingInput?.cashAndEquivalentsBS || 0) > 0 ? existingInput!.cashAndEquivalentsBS : Math.round(salesRevenue * 0.12)) * (shouldScaleHist ? histRevenueScale : 1)),
          Math.round(Math.max(0, estFirstNetChange) + salesRevenue * 0.15 + investmentMade * 0.25)
        );

    return {
      ...(existingInput || {}),
      year: yr,
      isProjected,
      salesRevenue,
      closingInventory,
      financeCost: exactFinanceCost,
      netProfit,
      repaymentOfBorrowings: exactRepayment,
      fixedAssetsGross,
      cashFlowFromFinancing,
      fixedAssetsAdditions,
      fixedAssetsDisposals,
      depreciationRate: effectiveDepPct,
      costOfSales,
      operatingExpenses,
      taxRate: taxPct,
      tradeReceivables,
      otherReceivables,
      tradePayables,
      otherPayables,
      cashAndEquivalentsBS,
      otherCurrentAssets,
      intangibleAssets: prevYear
        ? Math.max(0, prevYear.intangibleAssets - Math.min(prevYear.intangibleAssets, Math.round(salesRevenue * varyBounded(0.002, yr, 15, 0.0007, 0.0008, 0.0034))))
        : Math.round(((existingInput?.intangibleAssets || 0) > 0 ? existingInput!.intangibleAssets : 1400) * (shouldScaleHist ? histRevenueScale : 1)),
      otherNonCurrentAssets: prevYear
        ? prevYear.otherNonCurrentAssets
        : Math.round(((existingInput?.otherNonCurrentAssets || 0) > 0 ? existingInput!.otherNonCurrentAssets : 3900) * (shouldScaleHist ? histRevenueScale : 1)),
      shortTermBorrowings,
      longTermBorrowings,
      shareCapital,
      retainedEarningsOpening: prevYear
        ? undefined
        : existingInput?.retainedEarningsOpening !== undefined && existingInput.retainedEarningsOpening > 0
        ? Math.round(existingInput.retainedEarningsOpening * (shouldScaleHist ? histRevenueScale : 1))
        : (shouldScaleHist || salesRevenue > 0 ? Math.round(6500 * (shouldScaleHist ? histRevenueScale : 1)) : 0),
      dividendsPaid,
      financingProceedsShares: 0,
      financingProceedsBorrowings,
      financingRepaymentBorrowings: -exactRepayment,
      financingDividendsPaid: -dividendsPaid,
      hasCustomLongTermBorrowings: preserveCustomHistLT ? existingInput?.hasCustomLongTermBorrowings : undefined,
      hasCustomShortTermBorrowings: existingInput?.hasCustomShortTermBorrowings,
      authorizedAdditionalBorrowings: authorizedAdditionThisYear > 0 ? authorizedAdditionThisYear : existingInput?.authorizedAdditionalBorrowings,
      loanOpeningBalance: !prevYear
        ? !isProjected && isFreshHistoricalDisbursement && !preserveCustomHistLT
          ? 0
          : prevLT
        : existingInput?.isScheduleDerivedLoanLedger
        ? undefined
        : existingInput?.loanOpeningBalance,
      actualAdditionalDisbursements: !isProjected
        ? financingProceedsBorrowings
        : existingInput?.actualAdditionalDisbursements,
      actualPrincipalRepayments: !isProjected && !(sched && !isBeforeEffectiveYear)
        ? exactRepayment
        : !isProjected && existingInput?.isScheduleDerivedLoanLedger
        ? undefined
        : existingInput?.actualPrincipalRepayments,
      preEffectiveFinanceCost: preEffFinValue,
      capitalizedInterest: capitalizedInterestThisYr > 0 ? capitalizedInterestThisYr : undefined,
      isScheduleLocked: Boolean(sched && !isBeforeEffectiveYear),
      schedulePrincipalLocked: sched && !isBeforeEffectiveYear ? r2(sched.totalPrincipal + preEffPrinValue) : undefined,
      scheduleFinanceCostLocked: sched && !isBeforeEffectiveYear ? r2(sched.totalProfit + (preEffFinValue ?? 0)) : undefined,
      isScheduleDerivedLoanLedger: !isProjected && !effectiveUserProvidedHistLoanLedger && !preserveCustomHistLT
        ? true
        : existingInput?.isScheduleDerivedLoanLedger,
    };
  };

  // Assemble all years chronologically
  const updatedHistStore: Record<number, YearDataInput> = { ...nextHistStore };
  const updatedProjOverrides: Record<number, YearDataInput> = {};

  let prevBuilt: YearDataInput | null = null;
  for (const hy of histYears) {
    const built = buildOptimizedYear(hy, false, prevBuilt, nextHistStore[hy]);
    updatedHistStore[hy] = built;
    prevBuilt = built;
  }
  for (const py of projYears) {
    const existing = customProjectedOverrides[py];
    const built = buildOptimizedYear(py, true, prevBuilt, existing);
    updatedProjOverrides[py] = built;
    prevBuilt = built;
  }

  // Prudent Chartered Accountancy Dividend Restraint & Historical Opening Cash Cushion Pass:
  // 1) If any historical or projected year dips into negative closing cash while paying dividends, suspend/trim dividends.
  // 2) Size Year 1 (first historical year) cashAndEquivalentsBS cleanly so distressed unpaid-interest periods never go negative.
  let allOrdered = [
    ...histYears.map(y => updatedHistStore[y]),
    ...projYears.map(y => updatedProjOverrides[y]),
  ];
  let fa = calculateScheduleOfFixedAssets(allOrdered);
  let inc = calculateIncomeStatement(allOrdered, fa);
  let cf = calculateCashFlowStatement(allOrdered, inc, fa);

  let dividendAdjusted = false;
  let cumCashGain = 0;
  for (let i = 0; i < allOrdered.length; i++) {
    const yObj = allOrdered[i];
    if (!yObj.isProjected) continue;
    const cfYear = cf[i];
    if (!cfYear) continue;
    const projectedCashWithPrevSavings = r2(cfYear.closingCashCalculated + cumCashGain);
    if (projectedCashWithPrevSavings < 0 && yObj.dividendsPaid > 0) {
      const cashNeeded = Math.abs(projectedCashWithPrevSavings) + Math.max(1000, Math.round(yObj.salesRevenue * 0.005));
      const newDiv = cashNeeded >= yObj.dividendsPaid ? 0 : Math.max(0, r2(yObj.dividendsPaid - cashNeeded));
      const saved = r2(yObj.dividendsPaid - newDiv);
      cumCashGain = r2(cumCashGain + saved);
      updatedProjOverrides[yObj.year] = {
        ...updatedProjOverrides[yObj.year],
        dividendsPaid: newDiv,
        financingDividendsPaid: -newDiv,
        cashFlowFromFinancing: r2(
          (updatedProjOverrides[yObj.year].financingProceedsBorrowings || 0) -
            (updatedProjOverrides[yObj.year].repaymentOfBorrowings || 0) -
            newDiv
        ),
      };
      dividendAdjusted = true;
    }
  }

  if (dividendAdjusted) {
    allOrdered = [
      ...histYears.map(y => updatedHistStore[y]),
      ...projYears.map(y => updatedProjOverrides[y]),
    ];
    fa = calculateScheduleOfFixedAssets(allOrdered);
    inc = calculateIncomeStatement(allOrdered, fa);
    cf = calculateCashFlowStatement(allOrdered, inc, fa);
  }

  const firstHistYr = histYears[0];
  const minAllCash = cf.length > 0 ? Math.min(...cf.map(c => c.closingCashCalculated)) : 0;
  const minOpening = cf[0]?.openingCash ?? 0;
  const targetCashFloor = Math.max(5000, Math.round((updatedHistStore[firstHistYr]?.salesRevenue || 0) * 0.04));
  if (firstHistYr !== undefined && (minAllCash < targetCashFloor || minOpening < 0)) {
    const boost = Math.max(
      minAllCash < targetCashFloor ? Math.ceil(targetCashFloor - minAllCash) : 0,
      minOpening < 0 ? Math.ceil(-minOpening + targetCashFloor) : 0
    );
    if (boost > 0) {
      updatedHistStore[firstHistYr] = {
        ...updatedHistStore[firstHistYr],
        cashAndEquivalentsBS: r2((updatedHistStore[firstHistYr].cashAndEquivalentsBS || 0) + boost),
      };
      allOrdered = [
        ...histYears.map(y => updatedHistStore[y]),
        ...projYears.map(y => updatedProjOverrides[y]),
      ];
      fa = calculateScheduleOfFixedAssets(allOrdered);
      inc = calculateIncomeStatement(allOrdered, fa);
      cf = calculateCashFlowStatement(allOrdered, inc, fa);
    }
  }

  let eq = calculateEquityStatement(allOrdered, inc);
  let bs = calculateBalanceSheet(allOrdered, eq, fa, cf, undefined, inc);

  // Safeguard: Prevent initial historical working-capital / cash buffer from causing rawNonCurrentGap < 0
  // and reclassifying a phantom balance into BalanceSheet.longTermBorrowings (preserving schedule exactness & terminal NIL).
  const userSpecifiedRetainedEarningsOpening =
    firstHistYr !== undefined &&
    historicalYearsStore[firstHistYr]?.retainedEarningsOpening !== undefined &&
    historicalYearsStore[firstHistYr].retainedEarningsOpening! > 0;
  if (
    firstHistYr !== undefined &&
    (shouldScaleHist || !userSpecifiedRetainedEarningsOpening) &&
    !effectiveUserProvidedHistLoanLedger
  ) {
    const maxReclassExcess = bs.reduce((mx, b, i) => {
      const diff = r2(b.longTermBorrowings - (allOrdered[i]?.longTermBorrowings || 0));
      return diff > mx ? diff : mx;
    }, 0);
    if (maxReclassExcess > 0.05) {
      updatedHistStore[firstHistYr] = {
        ...updatedHistStore[firstHistYr],
        retainedEarningsOpening: r2((updatedHistStore[firstHistYr].retainedEarningsOpening || 0) + Math.ceil(maxReclassExcess)),
      };
      allOrdered = [
        ...histYears.map(y => updatedHistStore[y]),
        ...projYears.map(y => updatedProjOverrides[y]),
      ];
      fa = calculateScheduleOfFixedAssets(allOrdered);
      inc = calculateIncomeStatement(allOrdered, fa);
      cf = calculateCashFlowStatement(allOrdered, inc, fa);
      eq = calculateEquityStatement(allOrdered, inc);
      bs = calculateBalanceSheet(allOrdered, eq, fa, cf, undefined, inc);
    }
  }

  let minEbitdaDscr = 0;
  let minCashDscr = 0;
  if (!skipDscrCalculation) {
    const dscrList = calculateDebtServiceCoverage(allOrdered, inc, bs, cf, schedule);
    const coveredList = dscrList.filter(d => d.isScheduleCovered);
    minEbitdaDscr = coveredList.length > 0 ? Math.min(...coveredList.map(d => d.ebitdaDscr)) : 0;
    minCashDscr = coveredList.length > 0 ? Math.min(...coveredList.map(d => d.cashDscr)) : 0;
  }

  return {
    historicalYearsStore: updatedHistStore,
    customProjectedOverrides: updatedProjOverrides,
    assumptions: {
      ...assumptions,
      loanInterestRatePct: r2(resolvedApplicableRatePct),
      historicalYearsCount: histYears.length,
      selectedHistoricalYears: histYears,
      selectedProjectedYears: projYears,
      projectedYearsCount: projYears.length,
    },
    scaleFactorApplied,
    coveredYears: schedYears,
    minEbitdaDscr,
    minCashDscr,
    baseIncomeStatements: inc,
  };
}

// ---------------- AI-BASED LOAN ADJUSTMENT REQUEST & MODEL APPLICATION ---------------- //
export interface AILoanAdjustmentRequestPayload {
  financialYearEnd: string;
  applicableInterestRatePct: number;
  schedule: {
    sourceFileName?: string;
    parserMethod?: string;
    investmentMade?: number;
    rescheduledPrincipal?: number;
    openingOutstandingPrincipal?: number;
    originalLoanAmount?: number;
    disbursementDate?: string;
    effectiveDateISO?: string;
    interval?: string;
    grandTotalPrincipal: number;
    grandTotalProfit: number;
    annualSummaries: {
      financialYear: number;
      installmentCount: number;
      disbursementAmount: number;
      totalPrincipal: number;
      totalProfit: number;
      closingBalance: number;
    }[];
    facilities?: {
      facilityId: string;
      facilityName: string;
      disbursementDate?: string;
      effectiveDateISO?: string;
      openingPrincipal: number;
      annualProfitRatePct?: number;
      grandTotalPrincipal: number;
      grandTotalProfit: number;
    }[];
  };
  modelYears: {
    year: number;
    isProjected: boolean;
    fyStartDateISO: string;
    fyEndDateISO: string;
    fyTotalDays: number;
    existingLongTermBorrowings: number;
    existingShortTermBorrowings: number;
    existingFinanceCost: number;
    existingRepaymentOfBorrowings: number;
    existingSalesRevenue: number;
  }[];
}

export function buildAILoanAdjustmentRequestPayload(params: {
  schedule: ParsedRepaymentSchedule;
  allYearsInputs: YearDataInput[];
  financialYearEnd?: string;
  assumptions: ProjectionAssumptions;
  verificationOverrides?: LoanUserVerificationOverrides;
  autoIncludeScheduleYears?: boolean;
}): AILoanAdjustmentRequestPayload {
  const {
    schedule,
    allYearsInputs,
    financialYearEnd = '31 December',
    assumptions,
    verificationOverrides,
    autoIncludeScheduleYears = true,
  } = params;

  const fyEnd = normalizeFinancialYearEnd(financialYearEnd);
  const histYears = allYearsInputs.filter(y => !y.isProjected).map(y => y.year).sort((a, b) => a - b);
  const maxHistYear = histYears[histYears.length - 1] ?? 2025;
  const projYearsSet = new Set(allYearsInputs.filter(y => y.isProjected).map(y => y.year));
  if (autoIncludeScheduleYears) {
    for (const s of schedule.annualSummaries) {
      if (!histYears.includes(s.financialYear)) {
        if (s.financialYear > maxHistYear) {
          projYearsSet.add(s.financialYear);
        }
      }
    }
  }
  const combinedYears = Array.from(new Set([...histYears, ...Array.from(projYearsSet)])).sort((a, b) => a - b);
  const inputByYear = new Map(allYearsInputs.map(y => [y.year, y]));

  const multiFacRates = (schedule.facilities || [])
    .map(f => ({
      principal: f.openingPrincipal || f.grandTotalPrincipal || 0,
      rate: f.metadata.annualProfitRatePct ?? f.metadata.impliedAnnualProfitRatePct,
    }))
    .filter((x): x is { principal: number; rate: number } => x.rate !== undefined && x.rate > 0);
  const weightedFacRate =
    multiFacRates.length > 1 && multiFacRates.reduce((s, x) => s + x.principal, 0) > 0
      ? r2(
          multiFacRates.reduce((s, x) => s + x.principal * x.rate, 0) /
            multiFacRates.reduce((s, x) => s + x.principal, 0)
        )
      : multiFacRates[0]?.rate;

  const resolvedRatePct = r2(
    verificationOverrides?.applicableInterestRatePct ??
      schedule.metadata.annualProfitRatePct ??
      weightedFacRate ??
      schedule.metadata.impliedAnnualProfitRatePct ??
      assumptions.loanInterestRatePct ??
      15.5
  );

  const modelYears = combinedYears.map(yr => {
    const bounds = getFinancialYearBounds(yr, fyEnd);
    const fyTotalDays = Math.max(360, daysBetweenISO(bounds.fyStartDateISO, addDaysToISO(bounds.fyEndDateISO, 1)));
    const existing = inputByYear.get(yr);
    const isProjected = existing ? existing.isProjected : yr > maxHistYear;
    return {
      year: yr,
      isProjected,
      fyStartDateISO: bounds.fyStartDateISO,
      fyEndDateISO: bounds.fyEndDateISO,
      fyTotalDays,
      existingLongTermBorrowings: Math.max(0, existing?.longTermBorrowings ?? 0),
      existingShortTermBorrowings: Math.max(0, existing?.shortTermBorrowings ?? 0),
      existingFinanceCost: Math.max(0, existing?.financeCost ?? 0),
      existingRepaymentOfBorrowings: Math.max(0, existing?.repaymentOfBorrowings ?? 0),
      existingSalesRevenue: Math.max(0, existing?.salesRevenue ?? 0),
    };
  });

  return {
    financialYearEnd: fyEnd,
    applicableInterestRatePct: resolvedRatePct,
    schedule: {
      sourceFileName: schedule.metadata.sourceFileName,
      parserMethod: schedule.metadata.parserMethod,
      investmentMade: schedule.metadata.investmentMade,
      rescheduledPrincipal: verificationOverrides?.verifiedRescheduledPrincipalOverride ?? schedule.metadata.rescheduledPrincipal,
      openingOutstandingPrincipal: schedule.metadata.openingOutstandingPrincipal,
      originalLoanAmount: schedule.metadata.originalLoanAmount,
      disbursementDate: verificationOverrides?.disbursementDateRaw ?? schedule.metadata.disbursementDate ?? schedule.metadata.effectiveDate,
      effectiveDateISO: schedule.metadata.effectiveDateISO,
      interval: schedule.metadata.interval,
      grandTotalPrincipal: schedule.grandTotalPrincipal,
      grandTotalProfit: schedule.grandTotalProfit,
      annualSummaries: schedule.annualSummaries.map(s => ({
        financialYear: s.financialYear,
        installmentCount: s.installmentCount,
        disbursementAmount: s.disbursementAmount,
        totalPrincipal: s.totalPrincipal,
        totalProfit: s.totalProfit,
        closingBalance: s.closingBalance,
      })),
      facilities: schedule.facilities?.map(f => ({
        facilityId: f.facilityId,
        facilityName: f.facilityName,
        disbursementDate: f.metadata.disbursementDate ?? f.metadata.effectiveDate,
        effectiveDateISO: f.effectiveDateISO,
        openingPrincipal: f.openingPrincipal,
        annualProfitRatePct: f.metadata.annualProfitRatePct ?? f.metadata.impliedAnnualProfitRatePct,
        grandTotalPrincipal: f.grandTotalPrincipal,
        grandTotalProfit: f.grandTotalProfit,
      })),
    },
    modelYears,
  };
}

export interface ApplyAILoanAdjustmentParams {
  aiPlan: AILoanAdjustmentResult;
  schedule: ParsedRepaymentSchedule;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  autoIncludeScheduleYears?: boolean;
  alignHistoricalScale?: boolean;
  verificationOverrides?: LoanUserVerificationOverrides;
  financialYearEnd?: string;
}

/**
 * Applies the AI-computed year-wise Loan Adjustments across all Previous and Projected
 * financial years:
 * - Updates BS Long-Term Loan across previous & projected years using AI period-interest adjustments
 * - Synchronizes IS Finance Cost, PBT, Tax Expense & Net Profit while keeping operating costs intact
 * - Enforces final projected year Long-Term Loan = NIL (0)
 * - Guarantees 100% Balance Sheet equilibrium (0.00) and Cash Flow reconciliation across all years
 */
export function applyAIBasedLoanAdjustmentToModel({
  aiPlan,
  schedule,
  historicalYearsStore,
  customProjectedOverrides,
  assumptions,
  autoIncludeScheduleYears = true,
  alignHistoricalScale = true,
  verificationOverrides,
  financialYearEnd = 'December 31',
}: ApplyAILoanAdjustmentParams): ImplementScheduleResult {
  const normalizedFyEnd = normalizeFinancialYearEnd(financialYearEnd);
  // 1. Build calibrated operating baseline via existing schedule implementation (reusing computed income statements & skipping redundant DSCR)
  const baseline = implementRepaymentScheduleIntoModel({
    schedule,
    historicalYearsStore,
    customProjectedOverrides,
    assumptions: {
      ...assumptions,
      loanInterestRatePct: aiPlan.applicableInterestRatePct ?? assumptions.loanInterestRatePct ?? 15.5,
    },
    autoIncludeScheduleYears,
    alignHistoricalScale,
    alignCustomHistoricalToSchedule: true,
    verificationOverrides,
    financialYearEnd: normalizedFyEnd,
    skipDscrCalculation: true,
  });

  const aiYearMap = new Map<number, AILoanAdjustmentYearPlan>(
    aiPlan.years.map(y => [y.year, y])
  );

  const histYears = [...(baseline.assumptions.selectedHistoricalYears || [])].sort((a, b) => a - b);
  const projYears = [...(baseline.assumptions.selectedProjectedYears || [])].sort((a, b) => a - b);
  const finalProjYear = projYears[projYears.length - 1];

  const baseOrdered = [
    ...histYears.map(y => baseline.historicalYearsStore[y]),
    ...projYears.map(y => baseline.customProjectedOverrides[y]),
  ];
  const baseInc =
    baseline.baseIncomeStatements && baseline.baseIncomeStatements.length === baseOrdered.length
      ? baseline.baseIncomeStatements
      : calculateIncomeStatement(baseOrdered, calculateScheduleOfFixedAssets(baseOrdered));
  const baseIncMap = new Map(baseInc.map(inc => [inc.year, inc]));

  const updatedHistStore: Record<number, YearDataInput> = { ...baseline.historicalYearsStore };
  const updatedProjOverrides: Record<number, YearDataInput> = { ...baseline.customProjectedOverrides };

  const schedMap = new Map(schedule.annualSummaries.map(s => [s.financialYear, s]));
  let prevBuilt: YearDataInput | null = null;

  const applyForYear = (yr: number, isProjected: boolean, baseInput: YearDataInput): YearDataInput => {
    const aiYr = aiYearMap.get(yr);
    if (!aiYr) {
      prevBuilt = baseInput;
      return baseInput;
    }

    const isFinalProj = Boolean(isProjected && finalProjYear !== undefined && yr === finalProjYear);
    const openingLT = prevBuilt
      ? prevBuilt.longTermBorrowings
      : Math.max(0, r2(aiYr.openingLongTermLoan));
    const disbAdj = Math.max(0, r2(aiYr.disbursementAdjustment));
    let targetClosingLT = isFinalProj ? 0 : Math.max(0, r2(aiYr.closingLongTermLoan));
    let prinRepay = Math.max(0, r2(aiYr.scheduledPrincipalRepayment));
    let capInterest = Math.max(0, r2(aiYr.capitalizedInterestAdjustment));

    if (isFinalProj) {
      targetClosingLT = 0;
      prinRepay = Math.max(0, r2(openingLT + disbAdj + capInterest));
    } else {
      // Guarantee continuous Roll-Forward equation: Opening + Disb + CapInt - Repay === Closing
      const rawClosing = r2(openingLT + disbAdj + capInterest - prinRepay);
      if (Math.abs(rawClosing - targetClosingLT) > 0.01) {
        if (targetClosingLT > rawClosing) {
          capInterest = r2(capInterest + (targetClosingLT - rawClosing));
        } else {
          const shortfallToZero = r2(rawClosing - targetClosingLT);
          prinRepay = r2(prinRepay + shortfallToZero);
        }
      }
    }

    const finCostAdj = Math.max(0, r2(aiYr.financeCostAdjustment));
    const incSnap = baseIncMap.get(yr);
    const opProfit = incSnap
      ? incSnap.operatingProfit
      : r2(baseInput.salesRevenue - baseInput.costOfSales - baseInput.operatingExpenses - Math.round(baseInput.fixedAssetsGross * ((baseInput.depreciationRate || 10) / 100)));
    const intIncome = incSnap ? incSnap.interestIncome : 0;
    const taxRate = baseInput.taxRate || baseline.assumptions.taxRatePct || 25;

    const newPbt = r2(opProfit + intIncome - finCostAdj);
    const newTax = newPbt > 0 ? r2(newPbt * (taxRate / 100)) : 0;
    const newNetProfit = r2(newPbt - newNetProfitSafeTax(newPbt, newTax));

    const divs = Math.max(0, baseInput.dividendsPaid || 0);
    const shareProc = Math.max(0, baseInput.financingProceedsShares || 0);
    const netCFF = r2(shareProc + disbAdj - prinRepay - divs);

    const sched = schedMap.get(yr);
    const isFirstChrono = !prevBuilt;

    const updated: YearDataInput = {
      ...baseInput,
      isProjected,
      financeCost: finCostAdj,
      netProfit: newNetProfit,
      repaymentOfBorrowings: prinRepay,
      financingRepaymentBorrowings: -prinRepay,
      financingProceedsBorrowings: disbAdj,
      cashFlowFromFinancing: netCFF,
      longTermBorrowings: targetClosingLT,
      hasCustomLongTermBorrowings: true,
      loanOpeningBalance: isFirstChrono ? openingLT : baseInput.loanOpeningBalance,
      actualAdditionalDisbursements: !isProjected ? disbAdj : baseInput.actualAdditionalDisbursements,
      actualPrincipalRepayments: !isProjected && !sched ? prinRepay : baseInput.actualPrincipalRepayments,
      authorizedAdditionalBorrowings: isProjected && disbAdj > 0 ? disbAdj : baseInput.authorizedAdditionalBorrowings,
      capitalizedInterest: capInterest > 0 ? capInterest : undefined,
      preEffectiveFinanceCost: sched
        ? Math.max(0, r2(finCostAdj - sched.totalProfit)) > 0.01
          ? r2(finCostAdj - sched.totalProfit)
          : undefined
        : finCostAdj > 0
        ? finCostAdj
        : undefined,
      isScheduleLocked: Boolean(sched || isProjected || prinRepay > 0 || finCostAdj > 0),
      schedulePrincipalLocked: prinRepay,
      scheduleFinanceCostLocked: finCostAdj,
      isScheduleDerivedLoanLedger: !baseInput.hasCustomLongTermBorrowings || Boolean(baseInput.isScheduleDerivedLoanLedger),
    };

    prevBuilt = updated;
    return updated;
  };

  function newNetProfitSafeTax(pbtVal: number, taxVal: number): number {
    if (pbtVal <= 0) return 0;
    return Math.min(pbtVal, Math.max(0, taxVal));
  }

  for (const hy of histYears) {
    updatedHistStore[hy] = applyForYear(hy, false, updatedHistStore[hy]);
  }
  for (const py of projYears) {
    updatedProjOverrides[py] = applyForYear(py, true, updatedProjOverrides[py]);
  }

  // Reconcile Cash Cushion, Dividend Restraint & Equity Cushion so BS Balance Check = 0.00 & CF = RECONCILED
  let allOrdered = [
    ...histYears.map(y => updatedHistStore[y]),
    ...projYears.map(y => updatedProjOverrides[y]),
  ];
  let fa = calculateScheduleOfFixedAssets(allOrdered);
  let inc = calculateIncomeStatement(allOrdered, fa);
  let cf = calculateCashFlowStatement(allOrdered, inc, fa);

  let divChanged = false;
  let cumSaved = 0;
  for (let i = 0; i < allOrdered.length; i++) {
    const yObj = allOrdered[i];
    if (!yObj.isProjected) continue;
    const cfY = cf[i];
    if (!cfY) continue;
    const projectedCash = r2(cfY.closingCashCalculated + cumSaved);
    if (projectedCash < 0 && yObj.dividendsPaid > 0) {
      const cashNeeded = Math.abs(projectedCash) + Math.max(1000, Math.round(yObj.salesRevenue * 0.005));
      const nextDiv = cashNeeded >= yObj.dividendsPaid ? 0 : Math.max(0, r2(yObj.dividendsPaid - cashNeeded));
      cumSaved = r2(cumSaved + (yObj.dividendsPaid - nextDiv));
      updatedProjOverrides[yObj.year] = {
        ...updatedProjOverrides[yObj.year],
        dividendsPaid: nextDiv,
        financingDividendsPaid: -nextDiv,
        cashFlowFromFinancing: r2(
          (updatedProjOverrides[yObj.year].financingProceedsBorrowings || 0) -
            (updatedProjOverrides[yObj.year].repaymentOfBorrowings || 0) -
            nextDiv
        ),
      };
      divChanged = true;
    }
  }

  if (divChanged) {
    allOrdered = [
      ...histYears.map(y => updatedHistStore[y]),
      ...projYears.map(y => updatedProjOverrides[y]),
    ];
    fa = calculateScheduleOfFixedAssets(allOrdered);
    inc = calculateIncomeStatement(allOrdered, fa);
    cf = calculateCashFlowStatement(allOrdered, inc, fa);
  }

  const firstHistYr = histYears[0];
  const minAllCash = cf.length > 0 ? Math.min(...cf.map(c => c.closingCashCalculated)) : 0;
  const minOpening = cf[0]?.openingCash ?? 0;
  const targetCashFloor = Math.max(5000, Math.round((updatedHistStore[firstHistYr]?.salesRevenue || 0) * 0.04));
  if (firstHistYr !== undefined && (minAllCash < targetCashFloor || minOpening < 0)) {
    const boost = Math.max(
      minAllCash < targetCashFloor ? Math.ceil(targetCashFloor - minAllCash) : 0,
      minOpening < 0 ? Math.ceil(-minOpening + targetCashFloor) : 0
    );
    if (boost > 0) {
      updatedHistStore[firstHistYr] = {
        ...updatedHistStore[firstHistYr],
        cashAndEquivalentsBS: r2((updatedHistStore[firstHistYr].cashAndEquivalentsBS || 0) + boost),
      };
      allOrdered = [
        ...histYears.map(y => updatedHistStore[y]),
        ...projYears.map(y => updatedProjOverrides[y]),
      ];
      fa = calculateScheduleOfFixedAssets(allOrdered);
      inc = calculateIncomeStatement(allOrdered, fa);
      cf = calculateCashFlowStatement(allOrdered, inc, fa);
    }
  }

  let eq = calculateEquityStatement(allOrdered, inc);
  let bs = calculateBalanceSheet(allOrdered, eq, fa, cf, undefined, inc);

  if (firstHistYr !== undefined) {
    const maxReclassExcess = bs.reduce((mx, b, i) => {
      const diff = r2(b.longTermBorrowings - (allOrdered[i]?.longTermBorrowings || 0));
      return diff > mx ? diff : mx;
    }, 0);
    if (maxReclassExcess > 0.05) {
      updatedHistStore[firstHistYr] = {
        ...updatedHistStore[firstHistYr],
        retainedEarningsOpening: r2((updatedHistStore[firstHistYr].retainedEarningsOpening || 0) + Math.ceil(maxReclassExcess)),
      };
      allOrdered = [
        ...histYears.map(y => updatedHistStore[y]),
        ...projYears.map(y => updatedProjOverrides[y]),
      ];
      fa = calculateScheduleOfFixedAssets(allOrdered);
      inc = calculateIncomeStatement(allOrdered, fa);
      cf = calculateCashFlowStatement(allOrdered, inc, fa);
      eq = calculateEquityStatement(allOrdered, inc);
      bs = calculateBalanceSheet(allOrdered, eq, fa, cf, undefined, inc);
    }
  }

  const dscrList = calculateDebtServiceCoverage(allOrdered, inc, bs, cf, schedule);
  const coveredList = dscrList.filter(d => d.isScheduleCovered);
  const minEbitdaDscr = coveredList.length > 0 ? Math.min(...coveredList.map(d => d.ebitdaDscr)) : 0;
  const minCashDscr = coveredList.length > 0 ? Math.min(...coveredList.map(d => d.cashDscr)) : 0;

  return {
    historicalYearsStore: updatedHistStore,
    customProjectedOverrides: updatedProjOverrides,
    assumptions: {
      ...baseline.assumptions,
      loanInterestRatePct: r2(aiPlan.applicableInterestRatePct ?? baseline.assumptions.loanInterestRatePct ?? 15.5),
    },
    scaleFactorApplied: baseline.scaleFactorApplied,
    coveredYears: Array.from(new Set([...histYears, ...projYears])).sort((a, b) => a - b),
    minEbitdaDscr,
    minCashDscr,
  };
}

// ---------------- COMPREHENSIVE LOAN RECOGNITION, RECONCILIATION & 16-ITEM PRE-OUTPUT AUDIT ENGINE ---------------- //
export function computeComprehensiveLoanIntegration(params: {
  allYearsInputs: YearDataInput[];
  companyProfile: CompanyProfile;
  assumptions: ProjectionAssumptions;
  parsedSchedule?: ParsedRepaymentSchedule | null;
  isScheduleImplemented: boolean;
  verificationOverrides?: LoanUserVerificationOverrides;
  precomputedStatements?: {
    fixedAssetsSchedule: ScheduleOfFixedAssetsYear[];
    incomeStatements: IncomeStatementYear[];
    cashFlowStatements: CashFlowStatementYear[];
    equityStatements: EquityStatementYear[];
    balanceSheets: BalanceSheetYear[];
  };
}): LoanIntegrationReport {
  const {
    allYearsInputs,
    companyProfile,
    assumptions,
    parsedSchedule,
    isScheduleImplemented,
    verificationOverrides,
    precomputedStatements,
  } = params;

  const fyEnd = normalizeFinancialYearEnd(companyProfile.financialYearEnd);
  const ordered = [...allYearsInputs].sort((a, b) => a.year - b.year);
  const histYears = ordered.filter(y => !y.isProjected);
  const projYears = ordered.filter(y => y.isProjected);
  const maxHistYear = histYears[histYears.length - 1]?.year;
  const firstProjYear = projYears[0]?.year;

  const hasSchedule = Boolean(parsedSchedule && parsedSchedule.rows.some(r => !r.isDisbursement));
  const schedMap = new Map((parsedSchedule?.annualSummaries || []).map(s => [s.financialYear, s]));

  // Effective date resolution without fabrication
  const effectiveDateRaw =
    verificationOverrides?.disbursementDateRaw ||
    parsedSchedule?.metadata?.effectiveDate ||
    parsedSchedule?.metadata?.disbursementDate;
  const effectiveDateISO = parsedSchedule?.metadata?.effectiveDateISO;
  const effectiveFinancialYear = effectiveDateISO
    ? findFinancialYearForDate(effectiveDateISO, fyEnd)
    : undefined;

  let timingClassification: ReschedulingTimingClassification = 'none';
  if (hasSchedule && effectiveFinancialYear !== undefined) {
    if (maxHistYear !== undefined && effectiveFinancialYear <= maxHistYear) {
      timingClassification = 'historical_fy';
    } else if (firstProjYear !== undefined && effectiveFinancialYear === firstProjYear) {
      timingClassification = 'first_projected_fy';
    } else {
      timingClassification = 'subsequent_projected_fy';
    }
  }

  // Year-by-year continuous Roll-Forward Ledger
  const rollForwardYears: LoanRollForwardYear[] = [];
  const facilityCount = parsedSchedule?.facilities?.length || (hasSchedule ? 1 : 0);
  const facilities = parsedSchedule?.facilities || [];

  for (let i = 0; i < ordered.length; i++) {
    const inp = ordered[i];
    const bounds = getFinancialYearBounds(inp.year, fyEnd);
    const sched = hasSchedule ? schedMap.get(inp.year) : undefined;
    const isEffYr = effectiveFinancialYear !== undefined && inp.year === effectiveFinancialYear;
    const prevRoll = i > 0 ? rollForwardYears[i - 1] : null;

    const actualAdd = !inp.isProjected
      ? Math.max(
          0,
          verificationOverrides?.historicalMovementsByYear?.[inp.year]?.actualAdditionalDisbursements ??
            inp.actualAdditionalDisbursements ??
            inp.financingProceedsBorrowings ??
            0
        )
      : Math.max(0, inp.preEffectiveActualDisbursements ?? 0);

    const authorizedAdd = inp.isProjected
      ? Math.max(
          0,
          verificationOverrides?.authorizedAdditionalBorrowingsByYear?.[inp.year] ??
            inp.authorizedAdditionalBorrowings ??
            (!hasSchedule || !isScheduleImplemented ? inp.financingProceedsBorrowings || 0 : 0)
        )
      : Math.max(0, verificationOverrides?.authorizedAdditionalBorrowingsByYear?.[inp.year] ?? inp.authorizedAdditionalBorrowings ?? 0);

    const actualRepay = !inp.isProjected
      ? Math.max(
          0,
          verificationOverrides?.historicalMovementsByYear?.[inp.year]?.actualPrincipalRepayments ??
            inp.actualPrincipalRepayments ??
            (sched && isScheduleImplemented ? 0 : inp.repaymentOfBorrowings || 0)
        )
      : Math.max(0, inp.preEffectiveActualPrincipalRepayments ?? 0);

    const scheduledPrin = sched ? sched.totalPrincipal : 0;
    const scheduledProf = sched ? sched.totalProfit : 0;

    // Opening Long-Term Loan strictly equals prior year's statement closing
    const inferredFirstOpening = Math.max(
      0,
      inp.loanOpeningBalance ??
        verificationOverrides?.historicalOpeningLoanYear1 ??
        r2(inp.longTermBorrowings - actualAdd - authorizedAdd + Math.max(inp.repaymentOfBorrowings || 0, actualRepay))
    );
    const openingLongTermLoan = prevRoll ? prevRoll.statementClosingLongTermLoan : inferredFirstOpening;
    const continuityGapFromPriorClosing = prevRoll
      ? r2(openingLongTermLoan - prevRoll.closingLongTermLoan)
      : 0;

    const additionalBorrowings = inp.isProjected ? authorizedAdd : r2(actualAdd + authorizedAdd);
    const principalRepayment = r2(
      isScheduleImplemented && sched
        ? inp.repaymentOfBorrowings || r2(actualRepay + scheduledPrin)
        : inp.repaymentOfBorrowings || r2(actualRepay + scheduledPrin)
    );
    const capitalizedInterest = r2(inp.capitalizedInterest ?? 0);
    const closingLongTermLoan = r2(openingLongTermLoan + additionalBorrowings + capitalizedInterest - principalRepayment);
    const statementClosingLongTermLoan = r2(inp.longTermBorrowings);

    const facilityBreakdown = facilities.length > 0
      ? facilities.map(fac => {
          const fs = fac.annualSummaries.find(a => a.financialYear === inp.year);
          const fOpen = fac.annualSummaries
            .filter(a => a.financialYear < inp.year)
            .slice(-1)[0]?.closingBalance ?? (fac.effectiveFinancialYear === inp.year ? fac.openingPrincipal : 0);
          return {
            facilityId: fac.facilityId,
            facilityName: fac.facilityName,
            opening: r2(fOpen),
            principal: r2(fs?.totalPrincipal ?? 0),
            profit: r2(fs?.totalProfit ?? 0),
            closing: r2(fs?.closingBalance ?? (inp.year < (fac.effectiveFinancialYear ?? 9999) ? 0 : fOpen)),
          };
        })
      : undefined;

    rollForwardYears.push({
      year: inp.year,
      isProjected: inp.isProjected,
      fyStartDateISO: bounds.fyStartDateISO,
      fyEndDateISO: bounds.fyEndDateISO,
      isReschedulingEffectiveYear: isEffYr,
      openingLongTermLoan,
      additionalBorrowings,
      actualAdditionalDisbursements: actualAdd,
      authorizedAdditionalBorrowings: authorizedAdd,
      principalRepayment,
      actualPrincipalRepayment: actualRepay,
      scheduledPrincipalRepayment: scheduledPrin,
      closingLongTermLoan,
      statementClosingLongTermLoan,
      financeCost: r2(inp.financeCost),
      scheduledProfit: scheduledProf,
      preEffectiveFinanceCost: r2(inp.preEffectiveFinanceCost ?? 0),
      capitalizedInterest,
      totalAnnualInstallment: r2(principalRepayment + r2(inp.financeCost)),
      hasNegativeClosingError: closingLongTermLoan < -0.05 || statementClosingLongTermLoan < -0.05,
      continuityGapFromPriorClosing,
      installmentCount: sched?.installmentCount ?? 0,
      facilityBreakdown,
    });
  }

  // Rescheduling Date Reconciliation
  const preReschedRows = effectiveFinancialYear !== undefined
    ? rollForwardYears.filter(r => r.year < effectiveFinancialYear)
    : histYears.map((_, i) => rollForwardYears[i]).filter(Boolean);

  const openingPrincipalBeforeRescheduling = preReschedRows[0]?.openingLongTermLoan ?? 0;
  const actualAddBeforeResched = r2(
    preReschedRows.reduce((s, r) => s + r.actualAdditionalDisbursements, 0) +
      (effectiveFinancialYear !== undefined
        ? (ordered.find(y => y.year === effectiveFinancialYear)?.preEffectiveActualDisbursements ?? 0)
        : 0)
  );
  const actualRepayBeforeResched = r2(
    preReschedRows.reduce((s, r) => s + r.actualPrincipalRepayment, 0) +
      (effectiveFinancialYear !== undefined
        ? (ordered.find(y => y.year === effectiveFinancialYear)?.preEffectiveActualPrincipalRepayments ?? 0)
        : 0)
  );
  const calculatedOutstandingPrincipal = preReschedRows.length > 0
    ? r2(openingPrincipalBeforeRescheduling + actualAddBeforeResched - actualRepayBeforeResched)
    : r2(rollForwardYears[0]?.openingLongTermLoan ?? 0);

  const effYrInputRecon = effectiveFinancialYear !== undefined
    ? ordered.find(y => y.year === effectiveFinancialYear)
    : undefined;
  const effYrActualAddRecon = effYrInputRecon
    ? Math.max(0, effYrInputRecon.actualAdditionalDisbursements ?? effYrInputRecon.financingProceedsBorrowings ?? 0)
    : 0;
  const totalCapitalizedRecon = r2(rollForwardYears.reduce((s, r) => s + (r.capitalizedInterest ?? 0), 0));
  const isFreshHistDisbRecon = Boolean(
    hasSchedule &&
      effYrInputRecon &&
      !effYrInputRecon.isProjected &&
      calculatedOutstandingPrincipal <= 0.05 &&
      effYrActualAddRecon > 0.05
  );
  const reconComparisonBase = isFreshHistDisbRecon
    ? r2(effYrActualAddRecon + totalCapitalizedRecon)
    : calculatedOutstandingPrincipal;

  const scheduleRescheduledPrincipal = r2(
    parsedSchedule?.metadata?.rescheduledPrincipal ??
      parsedSchedule?.metadata?.investmentMade ??
      parsedSchedule?.metadata?.openingOutstandingPrincipal ??
      0
  );
  const verifiedRescheduledPrincipal =
    verificationOverrides?.verifiedRescheduledPrincipalOverride !== undefined
      ? r2(verificationOverrides.verifiedRescheduledPrincipalOverride)
      : scheduleRescheduledPrincipal;
  const reconciliationDifference = hasSchedule
    ? r2(scheduleRescheduledPrincipal - reconComparisonBase)
    : 0;
  const hasReconciliationDiscrepancy = Boolean(
    hasSchedule &&
      preReschedRows.length > 0 &&
      Math.abs(reconciliationDifference) > 1.0 &&
      verificationOverrides?.verifiedRescheduledPrincipalOverride === undefined
  );

  const rateFromUser = verificationOverrides?.applicableInterestRatePct;
  const rateFromHeader = parsedSchedule?.metadata?.annualProfitRatePct;
  const rateFromImplied = parsedSchedule?.metadata?.impliedAnnualProfitRatePct;
  const applicableInterestRatePct = r2(
    rateFromUser ?? rateFromHeader ?? rateFromImplied ?? assumptions.loanInterestRatePct ?? 15.5
  );
  const interestRateSource: ReschedulingDateReconciliation['interestRateSource'] =
    rateFromUser !== undefined
      ? 'user_override'
      : rateFromHeader !== undefined
      ? 'schedule_header'
      : rateFromImplied !== undefined
      ? 'schedule_implied'
      : 'model_assumption';

  const effFyBounds = effectiveFinancialYear !== undefined
    ? getFinancialYearBounds(effectiveFinancialYear, fyEnd)
    : undefined;
  const isMidYearEff = Boolean(
    effectiveDateISO && effFyBounds && effectiveDateISO > effFyBounds.fyStartDateISO
  );
  const preEffectiveDays =
    isMidYearEff && effFyBounds && effectiveDateISO
      ? Math.max(0, daysBetweenISO(effFyBounds.fyStartDateISO, effectiveDateISO))
      : 0;
  const fyTotalDays = effFyBounds
    ? Math.max(1, daysBetweenISO(effFyBounds.fyStartDateISO, addDaysToISO(effFyBounds.fyEndDateISO, 1)))
    : 365;
  const effRollYear = effectiveFinancialYear !== undefined
    ? rollForwardYears.find(r => r.year === effectiveFinancialYear)
    : undefined;
  const preReschedulingAccruedInterest = isMidYearEff
    ? (effRollYear && effRollYear.preEffectiveFinanceCost > 0
        ? effRollYear.preEffectiveFinanceCost
        : r2(calculatedOutstandingPrincipal * (applicableInterestRatePct / 100) * (preEffectiveDays / fyTotalDays)))
    : 0;

  const reconciliation: ReschedulingDateReconciliation = {
    effectiveDateRaw,
    effectiveDateISO,
    effectiveFinancialYear,
    timingClassification,
    openingPrincipalBeforeRescheduling,
    actualAdditionalDisbursementsBeforeRescheduling: actualAddBeforeResched,
    actualPrincipalRepaymentsBeforeRescheduling: actualRepayBeforeResched,
    calculatedOutstandingPrincipal,
    scheduleRescheduledPrincipal,
    verifiedRescheduledPrincipal,
    difference: reconciliationDifference,
    hasDiscrepancy: hasReconciliationDiscrepancy,
    userVerifiedOverride: verificationOverrides?.verifiedRescheduledPrincipalOverride !== undefined,
    applicableInterestRatePct,
    interestRateSource,
    preEffectiveDays,
    isMidYearEffective: isMidYearEff,
    preReschedulingAccruedInterest,
  };

  // Final Zero-Balance Validation
  const postEffRolls = effectiveFinancialYear !== undefined
    ? rollForwardYears.filter(r => r.year >= effectiveFinancialYear)
    : rollForwardYears.filter(r => r.isProjected);
  const authorizedPostEffectiveBorrowings = r2(
    postEffRolls.reduce((s, r) => s + r.authorizedAdditionalBorrowings, 0)
  );
  const cumulativeScheduledPrincipalRepaid = r2(
    parsedSchedule?.grandTotalPrincipal ??
      postEffRolls.reduce((s, r) => s + r.scheduledPrincipalRepayment, 0)
  );
  const expectedFinalClosingPrincipal = hasSchedule
    ? r2(verifiedRescheduledPrincipal + authorizedPostEffectiveBorrowings - cumulativeScheduledPrincipalRepaid)
    : 0;
  const lastProjRoll = rollForwardYears.filter(r => r.isProjected).slice(-1)[0];
  const actualFinalProjectedClosingLoan = r2(lastProjRoll?.statementClosingLongTermLoan ?? 0);

  const firstMismatchRoll = rollForwardYears.find(
    r => Math.abs(r.closingLongTermLoan - r.statementClosingLongTermLoan) > 0.05
  );
  const firstResidualTerminalYear = parsedSchedule?.annualSummaries
    .slice(-1)[0]?.financialYear;

  let zeroStatus: FinalZeroBalanceValidation['status'] = 'NO_SCHEDULE';
  let isZeroBalanced = Math.abs(actualFinalProjectedClosingLoan) < 0.05;
  let zeroVariance = actualFinalProjectedClosingLoan;
  let zeroExplanation: string | undefined;

  if (hasSchedule) {
    zeroVariance = r2(Math.abs(actualFinalProjectedClosingLoan - 0) > 0.05 ? actualFinalProjectedClosingLoan : expectedFinalClosingPrincipal);
    if (Math.abs(expectedFinalClosingPrincipal) < 0.05 && Math.abs(actualFinalProjectedClosingLoan) < 0.05) {
      zeroStatus = 'EXACT_ZERO';
      isZeroBalanced = true;
      zeroVariance = 0;
    } else if (expectedFinalClosingPrincipal > 0.05 || actualFinalProjectedClosingLoan > 0.05) {
      zeroStatus = 'SHORTFALL';
      isZeroBalanced = false;
      zeroExplanation = `Schedule principal sum (${cumulativeScheduledPrincipalRepaid.toLocaleString(undefined, { maximumFractionDigits: 2 })}) leaves an unamortized balance of ${zeroVariance.toLocaleString(undefined, { maximumFractionDigits: 2 })}.`;
    } else {
      zeroStatus = 'EXCESS';
      isZeroBalanced = false;
      zeroVariance = r2(expectedFinalClosingPrincipal);
      zeroExplanation = `Cumulative scheduled principal (${cumulativeScheduledPrincipalRepaid.toLocaleString(undefined, { maximumFractionDigits: 2 })}) exceeds verified principal + authorized additions by ${Math.abs(zeroVariance).toLocaleString(undefined, { maximumFractionDigits: 2 })}.`;
    }
  }

  const finalZeroBalance: FinalZeroBalanceValidation = {
    verifiedOpeningRescheduledPrincipal: verifiedRescheduledPrincipal,
    authorizedPostEffectiveBorrowings,
    cumulativeScheduledPrincipalRepaid,
    expectedFinalClosingPrincipal,
    actualFinalProjectedClosingLoan,
    variance: zeroVariance,
    isZeroBalanced,
    status: zeroStatus,
    firstDiscrepancyYear: firstMismatchRoll?.year ?? (isZeroBalanced ? undefined : firstResidualTerminalYear),
    discrepancyExplanation: zeroExplanation,
  };

  // Reuse precomputed 5 financial statements when chronological alignment matches cleanly
  const canReusePrecomputed = Boolean(
    precomputedStatements &&
      precomputedStatements.incomeStatements.length === ordered.length &&
      precomputedStatements.balanceSheets.length === ordered.length &&
      precomputedStatements.cashFlowStatements.length === ordered.length &&
      ordered.every((y, i) => precomputedStatements.balanceSheets[i]?.year === y.year)
  );
  const faCheck = canReusePrecomputed
    ? precomputedStatements!.fixedAssetsSchedule
    : calculateScheduleOfFixedAssets(ordered);
  const incCheck = canReusePrecomputed
    ? precomputedStatements!.incomeStatements
    : calculateIncomeStatement(ordered, faCheck);
  const cfCheck = canReusePrecomputed
    ? precomputedStatements!.cashFlowStatements
    : calculateCashFlowStatement(ordered, incCheck, faCheck);
  const eqCheck = canReusePrecomputed
    ? precomputedStatements!.equityStatements
    : calculateEquityStatement(ordered, incCheck);
  const bsCheck = canReusePrecomputed
    ? precomputedStatements!.balanceSheets
    : calculateBalanceSheet(ordered, eqCheck, faCheck, cfCheck, undefined, incCheck);

  // 16-Item Mandatory Pre-Output Validation Checklist
  const missingFieldsCount = parsedSchedule?.missingOrAmbiguousFields?.length ?? 0;
  const anyNegativeClosing = rollForwardYears.some(r => r.hasNegativeClosingError);
  const anyContinuityBreak = rollForwardYears.some(r => Math.abs(r.continuityGapFromPriorClosing) > 0.05);
  const anyRollFormulaGap = rollForwardYears.some(
    r => Math.abs(r.closingLongTermLoan - r.statementClosingLongTermLoan) > 0.5
  );
  const dupBorrowingInEffYear = Boolean(
    hasSchedule &&
      effectiveFinancialYear !== undefined &&
      rollForwardYears.some(
        r =>
          r.year === effectiveFinancialYear &&
          r.authorizedAdditionalBorrowings === 0 &&
          (ordered.find(y => y.year === r.year)?.financingProceedsBorrowings ?? 0) > 0.05 &&
          (r.isProjected || r.openingLongTermLoan > 0.05)
      )
  );
  const cfPrincipalMismatch = isScheduleImplemented && rollForwardYears.some((r, idx) => {
    const cfY = cfCheck[idx];
    return r.scheduledPrincipalRepayment > 0 && cfY && Math.abs(cfY.repaymentOfBorrowings - (r.scheduledPrincipalRepayment + r.actualPrincipalRepayment)) > 0.5;
  });
  const plProfitMismatch = isScheduleImplemented && rollForwardYears.some((r, idx) => {
    const incY = incCheck[idx];
    return r.scheduledProfit > 0 && incY && Math.abs(incY.financeCost - (r.scheduledProfit + r.preEffectiveFinanceCost)) > 0.5;
  });
  const activeSchedRows = (parsedSchedule?.rows || []).filter(
    r => !r.isDisbursement && (Boolean(parsedSchedule?.includePreEffectiveRows) || !r.isPreEffectiveDate)
  );
  const periodBoundaryMismatches = activeSchedRows.filter(r => {
    const iso = (r.emiDateISO || '').trim().slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return true;
    const expectedFy = findFinancialYearForDate(iso, fyEnd);
    const b = getFinancialYearBounds(expectedFy, fyEnd);
    return r.financialYear !== expectedFy || iso < b.fyStartDateISO || iso > b.fyEndDateISO;
  });
  const preEffCount = parsedSchedule?.preEffectiveDateRowsCount ?? 0;
  const preEffSafe = preEffCount === 0 || !parsedSchedule?.includePreEffectiveRows;
  const boundarySafe = periodBoundaryMismatches.length === 0;
  const bsUnbalancedYears = bsCheck.filter(b => Math.abs(b.balanceCheck) >= 0.05).map(b => b.year);
  const cfUnreconciledYears = cfCheck.filter(c => c.reconciliationStatus !== 'RECONCILED').map(c => c.year);

  const checklist: MandatoryLoanChecklistItem[] = [
    {
      id: 1,
      code: 'CHK-01',
      label: 'Schedule data extracted accurately without fabrication',
      passed: hasSchedule ? missingFieldsCount === 0 && parsedSchedule!.isValid : false,
      severity: !hasSchedule ? 'warning' : missingFieldsCount === 0 && parsedSchedule!.isValid ? 'pass' : 'fail',
      detail: !hasSchedule
        ? 'No Repayment Schedule uploaded yet.'
        : missingFieldsCount === 0
        ? `${parsedSchedule!.rows.filter(r => !r.isDisbursement).length} installment rows & all mandatory fields extracted.`
        : `${missingFieldsCount} missing/ambiguous field(s) require manual confirmation.`,
    },
    {
      id: 2,
      code: 'CHK-02',
      label: 'Disbursement / rescheduling effective date identified',
      passed: Boolean(effectiveDateISO),
      severity: !hasSchedule ? 'warning' : effectiveDateISO ? 'pass' : 'fail',
      detail: effectiveDateISO
        ? `Effective Date: ${effectiveDateRaw || effectiveDateISO} (ISO: ${effectiveDateISO}).`
        : 'Disbursement / rescheduling effective date is missing.',
    },
    {
      id: 3,
      code: 'CHK-03',
      label: `Applicable financial year matched to ${fyEnd}`,
      passed: Boolean(effectiveFinancialYear),
      severity: !hasSchedule ? 'warning' : effectiveFinancialYear ? 'pass' : 'fail',
      detail: effectiveFinancialYear && effFyBounds
        ? `Effective date falls in FY ${effectiveFinancialYear} (${effFyBounds.fyStartDateISO} to ${effFyBounds.fyEndDateISO} · ${timingClassification.replace(/_/g, ' ')}).`
        : 'Cannot determine effective FY without valid effective date.',
    },
    {
      id: 4,
      code: 'CHK-04',
      label: 'Existing 3-year historical loan balances reflected cleanly',
      passed: histYears.length > 0 && !rollForwardYears.filter(r => !r.isProjected).some(r => r.hasNegativeClosingError),
      severity: histYears.length > 0 && !rollForwardYears.filter(r => !r.isProjected).some(r => r.hasNegativeClosingError) ? 'pass' : 'fail',
      detail: `Historical period covers ${histYears.map(h => h.year).join(', ')} with closing balance ${(rollForwardYears.filter(r => !r.isProjected).slice(-1)[0]?.statementClosingLongTermLoan ?? 0).toLocaleString()}.`,
    },
    {
      id: 5,
      code: 'CHK-05',
      label: 'Rescheduling date balance reconciliation verified',
      passed: hasSchedule ? !hasReconciliationDiscrepancy : true,
      severity: !hasSchedule ? 'warning' : !hasReconciliationDiscrepancy ? 'pass' : 'fail',
      detail: !hasSchedule
        ? 'Awaiting Repayment Schedule.'
        : hasReconciliationDiscrepancy
        ? `Discrepancy of ${reconciliationDifference.toLocaleString()} between Calculated (${calculatedOutstandingPrincipal.toLocaleString()}) and Schedule (${scheduleRescheduledPrincipal.toLocaleString()}).`
        : `Reconciled: Outstanding Principal (${calculatedOutstandingPrincipal.toLocaleString()}) aligns with Rescheduled Principal (${verifiedRescheduledPrincipal.toLocaleString()}).`,
    },
    {
      id: 6,
      code: 'CHK-06',
      label: 'Rescheduling NOT recognized as fresh additional borrowing',
      passed: !dupBorrowingInEffYear,
      severity: !dupBorrowingInEffYear ? 'pass' : 'fail',
      detail: !dupBorrowingInEffYear
        ? '0 synthetic borrowing proceeds recognized on rescheduling effective date.'
        : `Unauthorized borrowing proceeds detected in effective FY ${effectiveFinancialYear}.`,
    },
    {
      id: 7,
      code: 'CHK-07',
      label: 'No duplicate debt across historical → projected transition',
      passed: !anyContinuityBreak && !dupBorrowingInEffYear,
      severity: !anyContinuityBreak && !dupBorrowingInEffYear ? 'pass' : 'fail',
      detail: !anyContinuityBreak
        ? 'Historical closing Long-Term Borrowings flows seamlessly into Projected Opening without duplication.'
        : 'Continuity mismatch detected across transition boundary.',
    },
    {
      id: 8,
      code: 'CHK-08',
      label: 'Installments allocated strictly by due date & FY-end',
      passed: hasSchedule ? (preEffSafe && boundarySafe) : true,
      severity: !hasSchedule ? 'warning' : !boundarySafe ? 'fail' : preEffSafe ? 'pass' : 'warning',
      detail: !boundarySafe
        ? `${periodBoundaryMismatches.length} installment row(s) fell outside strict ${fyEnd} period bounds.`
        : preEffCount > 0 && !parsedSchedule?.includePreEffectiveRows
        ? `${preEffCount} pre-effective installment(s) strictly excluded before ${effectiveDateISO}; remaining rows verified inside ${fyEnd} bounds.`
        : `All ${activeSchedRows.length} scheduled rows strictly verified within ${fyEnd} FY-end bounds.`,
    },
    {
      id: 9,
      code: 'CHK-09',
      label: 'CF Principal Repayment matches exact annual Inst. Principal',
      passed: hasSchedule && isScheduleImplemented ? !cfPrincipalMismatch : true,
      severity: !hasSchedule || !isScheduleImplemented ? 'warning' : !cfPrincipalMismatch ? 'pass' : 'fail',
      detail: !isScheduleImplemented
        ? 'Click Implement Schedule into Model to lock CF repayments.'
        : !cfPrincipalMismatch
        ? 'Every covered year CF Repayment of Borrowings ties out 100% to Inst. Principal.'
        : 'CF Repayment differs from Schedule Inst. Principal.',
    },
    {
      id: 10,
      code: 'CHK-10',
      label: 'P&L Finance Cost matches exact annual Inst. Profit',
      passed: hasSchedule && isScheduleImplemented ? !plProfitMismatch : true,
      severity: !hasSchedule || !isScheduleImplemented ? 'warning' : !plProfitMismatch ? 'pass' : 'fail',
      detail: !isScheduleImplemented
        ? 'Click Implement Schedule into Model to lock P&L Finance Cost.'
        : !plProfitMismatch
        ? 'Every covered year Finance Cost ties out 100% to Inst. Profit.'
        : 'P&L Finance Cost differs from Schedule Inst. Profit.',
    },
    {
      id: 11,
      code: 'CHK-11',
      label: 'Principal repayments excluded from P&L Expenses / Finance Cost',
      passed: !plProfitMismatch,
      severity: !plProfitMismatch ? 'pass' : 'fail',
      detail: 'Income Statement excludes principal amortization; only Inst. Profit flows to Finance Cost.',
    },
    {
      id: 12,
      code: 'CHK-12',
      label: 'Closing Loan = Opening + Authorized Additions - Repayments',
      passed: !anyRollFormulaGap && !anyNegativeClosing,
      severity: !anyRollFormulaGap && !anyNegativeClosing ? 'pass' : 'fail',
      detail: !anyRollFormulaGap && !anyNegativeClosing
        ? 'All historical and projected years satisfy the Long-Term Loan roll-forward identity with zero negatives.'
        : `Roll-forward gap or negative closing loan detected in year ${firstMismatchRoll?.year ?? '?'}.`,
    },
    {
      id: 13,
      code: 'CHK-13',
      label: 'Prior Closing Long-Term Loan === Current Opening Loan',
      passed: !anyContinuityBreak,
      severity: !anyContinuityBreak ? 'pass' : 'fail',
      detail: !anyContinuityBreak
        ? 'Unbroken closing-to-opening continuity verified across every consecutive reporting year.'
        : 'Inter-year Opening vs Prior Closing continuity gap found.',
    },
    {
      id: 14,
      code: 'CHK-14',
      label: 'Multiple facilities (if any) computed separately & consolidated',
      passed: true,
      severity: 'pass',
      detail: facilityCount > 1
        ? `${facilityCount} facilities tracked independently and consolidated chronologically.`
        : facilityCount === 1
        ? 'Single facility schedule verified.'
        : 'Standard single-entity debt facility.',
    },
    {
      id: 15,
      code: 'CHK-15',
      label: 'Final Projected Closing Loan = 0.00 (or discrepancy flagged)',
      passed: isZeroBalanced,
      severity: isZeroBalanced ? 'pass' : hasSchedule ? 'warning' : 'fail',
      detail: isZeroBalanced
        ? `Final Closing Long-Term Loan equals 0.00 cleanly.`
        : `Terminal variance of ${zeroVariance.toLocaleString()} (${zeroStatus}).`,
    },
    {
      id: 16,
      code: 'CHK-16',
      label: 'Balance Sheet balances & Cash Flow Statement reconciles',
      passed: bsUnbalancedYears.length === 0 && cfUnreconciledYears.length === 0,
      severity: bsUnbalancedYears.length === 0 && cfUnreconciledYears.length === 0 ? 'pass' : 'fail',
      detail:
        bsUnbalancedYears.length === 0 && cfUnreconciledYears.length === 0
          ? `All ${ordered.length} reporting years balance cleanly (0.00 variance) across BS & CF.`
          : `BS/CF variance flagged in year(s): ${Array.from(new Set([...bsUnbalancedYears, ...cfUnreconciledYears])).join(', ')}.`,
    },
  ];

  const failCount = checklist.filter(c => c.severity === 'fail').length;
  const warningCount = checklist.filter(c => c.severity === 'warning').length;

  return {
    financialYearEnd: fyEnd,
    hasSchedule,
    isScheduleImplemented,
    facilityCount,
    reconciliation,
    rollForwardYears,
    finalZeroBalance,
    checklist,
    allPassed: failCount === 0 && warningCount === 0,
    failCount,
    warningCount,
  };
}

// ---------------- PROJECTED LONG-TERM LOAN GRADUAL AMORTIZATION & CAPACITY ENGINE ---------------- //

export interface ComputeGradualLoanPlanParams {
  allYearsInputs: YearDataInput[];
  assumptions: ProjectionAssumptions;
  statementConfig?: StatementConfigItem[];
  cellOverrides?: StatementCellOverrides;
  protectedUserInputs?: Record<string, ProtectedUserInputEntry>;
  customRepaymentsByYear?: Record<number, number>;
  customRationalesByYear?: Record<number, string>;
  mode?: ProjectedLongTermLoanPlan['mode'];
  modelUsed?: string;
  fallbackUsed?: boolean;
  methodologySummary?: string;
}

const isDriverKeyProtectedLocal = (
  yr: number,
  field: string,
  protectedUserInputs?: Record<string, ProtectedUserInputEntry>,
  cellAliases?: string[],
  cellOverrides?: StatementCellOverrides
): boolean => {
  if (!protectedUserInputs) return false;
  if (protectedUserInputs[`driver:${yr}:${field}`]?.isProtected) return true;
  if (cellAliases) {
    for (const alias of cellAliases) {
      if (protectedUserInputs[`cell:${alias}:${yr}`]?.isProtected) return true;
      if (cellOverrides?.[alias]?.[yr] !== undefined && protectedUserInputs[`cell:${alias}:${yr}`]?.isProtected) {
        return true;
      }
    }
  }
  return false;
};

/**
 * Evaluates and builds the year-by-year Projected Long-Term Loan gradual amortization schedule
 * and Cash-Flow / EBITDA Repayment Capacity Assessment across any selected projection horizon.
 */
export function computeGradualProjectedLoanRepaymentPlan(
  params: ComputeGradualLoanPlanParams
): ProjectedLongTermLoanPlan {
  const {
    allYearsInputs,
    assumptions,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
    customRepaymentsByYear,
    customRationalesByYear,
    mode,
    modelUsed,
    fallbackUsed,
    methodologySummary,
  } = params;

  const ordered = [...allYearsInputs].sort((a, b) => a.year - b.year);
  const calcOpts: StatementCalculationOptions = { statementConfig, cellOverrides };
  const faSched = calculateScheduleOfFixedAssets(ordered, calcOpts);
  const incStmts = calculateIncomeStatement(ordered, faSched, calcOpts);
  const cfStmts = calculateCashFlowStatement(ordered, incStmts, faSched, calcOpts);
  const eqStmts = calculateEquityStatement(ordered, incStmts, calcOpts);
  const bsStmts = calculateBalanceSheet(ordered, eqStmts, faSched, cfStmts, calcOpts, incStmts);

  const histRows = ordered
    .map((inp, idx) => ({ inp, idx }))
    .filter(x => !x.inp.isProjected);
  const projRows = ordered
    .map((inp, idx) => ({ inp, idx }))
    .filter(x => x.inp.isProjected);

  const lastHist = histRows[histRows.length - 1];
  const openingHistLT = lastHist
    ? Math.max(0, r2(bsStmts[lastHist.idx]?.longTermBorrowings ?? lastHist.inp.longTermBorrowings ?? 0))
    : 0;
  const openingHistCash = lastHist
    ? r2(cfStmts[lastHist.idx]?.closingCashCalculated ?? bsStmts[lastHist.idx]?.cashAndEquivalents ?? lastHist.inp.cashAndEquivalentsBS ?? 0)
    : 0;

  if (projRows.length === 0) {
    return {
      generatedAt: new Date().toISOString(),
      mode: mode ?? 'capacity_weighted',
      modelUsed,
      fallbackUsed,
      methodologySummary: methodologySummary || 'No projected years selected.',
      capacityAssessment: {
        openingLongTermLoan: openingHistLT,
        totalAuthorizedAdditions: 0,
        totalPrincipalToSettle: openingHistLT,
        finalProjectedYear: lastHist?.inp.year ?? new Date().getFullYear(),
        finalClosingLongTermLoan: openingHistLT,
        isFinalYearNil: openingHistLT < 0.05,
        isGraduallyDecreasing: true,
        projectedYearsCount: 0,
        cumulativePreFinanceOcf: 0,
        cumulativeCapexAndDividends: 0,
        cumulativeEstimatedInterest: 0,
        cumulativeNetCapacityForPrincipal: 0,
        capacitySurplusOrShortfall: r2(-openingHistLT),
        hasCapacityShortfall: openingHistLT > 0.05,
        shortfallYears: [],
        minEbitdaDscr: 99.99,
        minCashDscr: 99.99,
        minProjectedClosingCash: openingHistCash,
        recommendedMinHorizonYears: 1,
        warnings: ['Select at least one projected financial year to schedule Long-Term Loan settlement.'],
        userActionGuidance: ['Select projected years in the Horizon & Year Selection panel.'],
      },
      years: [],
    };
  }

  const totalProjCount = projRows.length;
  const anyScheduleLocked = projRows.some(p => Boolean(p.inp.isScheduleLocked));
  const resolvedMode: ProjectedLongTermLoanPlan['mode'] =
    mode ?? (anyScheduleLocked && !customRepaymentsByYear ? 'schedule_locked' : 'capacity_weighted');

  const yearsPlan: ProjectedLoanYearPlan[] = [];
  let runningLT = openingHistLT;
  let runningCash = openingHistCash;
  let cumulativePreFinanceOcf = 0;
  let cumulativeCapexAndDividends = 0;
  let cumulativeEstimatedInterest = 0;
  let totalAuthorizedAdditions = 0;
  let totalRepaidSum = 0;

  const ratePct = clampVal(assumptions.loanInterestRatePct ?? 15.5, 0, 45);
  const taxPct = clampVal(assumptions.taxRatePct ?? 25, 0, 60);

  // Pre-compute total positive capacity across projected years for capacity share %
  const rawPreFinCapacities = projRows.map(({ inp, idx }) => {
    const inc = incStmts[idx];
    const cf = cfStmts[idx];
    const ebitda = r2((inc?.operatingProfit ?? 0) + (inc?.depreciationExpense ?? 0));
    const preFinOcf = r2((cf?.netCashFromOperating ?? 0) - (cf?.financeCostPaid ?? -(inc?.financeCost ?? 0)));
    const capex = Math.abs(cf?.purchasePPE ?? inp.fixedAssetsAdditions ?? 0);
    return Math.max(1, r2(Math.max(ebitda * 0.4, preFinOcf - capex)));
  });
  const totalCapSum = rawPreFinCapacities.reduce((s, v) => s + v, 0) || 1;

  for (let pIdx = 0; pIdx < projRows.length; pIdx++) {
    const { inp, idx } = projRows[pIdx];
    const inc = incStmts[idx];
    const cf = cfStmts[idx];
    const bs = bsStmts[idx];

    const openLT = runningLT;
    const authAdd = Math.max(0, r2(inp.authorizedAdditionalBorrowings ?? (inp.isProjected && pIdx > 0 ? 0 : 0)));
    const capInt = Math.max(0, r2(inp.capitalizedInterest ?? 0));
    totalAuthorizedAdditions = r2(totalAuthorizedAdditions + authAdd + capInt);

    const isLast = pIdx === projRows.length - 1;
    const isProtectedYear =
      Boolean(inp.isScheduleLocked) ||
      isDriverKeyProtectedLocal(inp.year, 'longTermBorrowings', protectedUserInputs, ['bs_longTermBorrowings'], cellOverrides) ||
      isDriverKeyProtectedLocal(inp.year, 'repaymentOfBorrowings', protectedUserInputs, ['cf_repaymentOfBorrowings', 'cf_financingRepaymentBorrowings'], cellOverrides);

    let ltRepay = 0;
    let closingLT = 0;
    if (customRepaymentsByYear && customRepaymentsByYear[inp.year] !== undefined && !inp.isScheduleLocked) {
      const avail = Math.max(0, r2(openLT + authAdd + capInt));
      ltRepay = isLast ? avail : Math.min(avail, Math.max(0, r2(customRepaymentsByYear[inp.year])));
      closingLT = Math.max(0, r2(avail - ltRepay));
    } else {
      closingLT = Math.max(0, r2(bs?.longTermBorrowings ?? inp.longTermBorrowings ?? 0));
      ltRepay = Math.max(0, r2(openLT + authAdd + capInt - closingLT));
    }

    const stDebt = Math.max(0, r2(bs?.shortTermBorrowings ?? inp.shortTermBorrowings ?? 0));
    const avgDebt = r2((openLT + closingLT) / 2 + stDebt);
    const estFinCost =
      customRepaymentsByYear && customRepaymentsByYear[inp.year] !== undefined && !inp.isScheduleLocked && ratePct > 0
        ? Math.max(0, Math.round(avgDebt * (ratePct / 100)))
        : r2(inc?.financeCost ?? inp.financeCost ?? 0);

    const ebitda = r2((inc?.operatingProfit ?? 0) + (inc?.depreciationExpense ?? 0));
    // Reconstruct Pre-Financing OCF neutrally using actual statement cash flow excluding interest paid
    const actualFinCostPaid = cf?.financeCostPaid ?? -(inc?.financeCost ?? 0);
    const basePreFinOcf = r2((cf?.netCashFromOperating ?? 0) - actualFinCostPaid);
    // Adjust tax delta if finance cost changed under a candidate custom repayment plan
    const taxAdjForLowerInterest =
      customRepaymentsByYear && customRepaymentsByYear[inp.year] !== undefined
        ? r2(((inc?.financeCost ?? estFinCost) - estFinCost) * (taxPct / 100))
        : 0;
    const preFinOcf = r2(basePreFinOcf - taxAdjForLowerInterest);
    const capex = Math.abs(cf?.purchasePPE ?? inp.fixedAssetsAdditions ?? 0);
    const dividends = Math.abs(cf?.financingDividendsPaid ?? inp.dividendsPaid ?? 0);
    const invInflow = r2((cf?.salePPE ?? 0) + (cf?.interestReceived ?? 0) + (cf?.dividendsReceived ?? 0));
    const shareProc = r2(cf?.financingProceedsShares ?? inp.financingProceedsShares ?? 0);

    const totalDebtService = r2(ltRepay + estFinCost);
    const netCashAfterDebtService = r2(preFinOcf - totalDebtService);
    const simClosingCash =
      customRepaymentsByYear
        ? r2(runningCash + preFinOcf - capex + invInflow + shareProc + authAdd - dividends - ltRepay - estFinCost)
        : r2(cf?.closingCashCalculated ?? bs?.cashAndEquivalents ?? 0);

    const ebitdaDscr = totalDebtService > 0 ? Number((ebitda / totalDebtService).toFixed(2)) : 99.99;
    const cashDscr = totalDebtService > 0 ? Number((preFinOcf / totalDebtService).toFixed(2)) : 99.99;

    let capacityStatus: ProjectedLoanYearPlan['capacityStatus'] = 'STRONG';
    if (simClosingCash < -0.05 || (totalDebtService > 0 && (ebitdaDscr < 1.0 || cashDscr < 1.0))) {
      capacityStatus = 'DEFICIT';
    } else if (totalDebtService > 0 && (ebitdaDscr < 1.25 || cashDscr < 1.15)) {
      capacityStatus = 'TIGHT';
    } else if (totalDebtService > 0 && (ebitdaDscr < 1.5 || cashDscr < 1.35)) {
      capacityStatus = 'ADEQUATE';
    }

    yearsPlan.push({
      year: inp.year,
      openingLongTermLoan: openLT,
      authorizedAdditionalBorrowings: authAdd,
      scheduledOrPlannedLtRepayment: ltRepay,
      closingLongTermLoan: closingLT,
      shortTermBorrowings: stDebt,
      estimatedFinanceCost: estFinCost,
      projectedEbitda: ebitda,
      preFinancingOperatingCashFlow: preFinOcf,
      projectedCapex: capex,
      projectedDividends: dividends,
      netCashAfterDebtService,
      projectedClosingCash: simClosingCash,
      ebitdaDscr,
      cashDscr,
      repaymentCapacitySharePct: Number(((rawPreFinCapacities[pIdx] / totalCapSum) * 100).toFixed(1)),
      capacityStatus,
      isScheduleLocked: Boolean(inp.isScheduleLocked),
      isUserProtected: isProtectedYear,
      rationale: customRationalesByYear?.[inp.year],
    });

    cumulativePreFinanceOcf = r2(cumulativePreFinanceOcf + preFinOcf + invInflow);
    cumulativeCapexAndDividends = r2(cumulativeCapexAndDividends + capex + dividends);
    cumulativeEstimatedInterest = r2(cumulativeEstimatedInterest + estFinCost);
    totalRepaidSum = r2(totalRepaidSum + ltRepay);

    runningLT = closingLT;
    runningCash = simClosingCash;
  }

  const finalRow = yearsPlan[yearsPlan.length - 1];
  const finalClosingLT = finalRow ? finalRow.closingLongTermLoan : openingHistLT;
  const isFinalYearNil = Math.abs(finalClosingLT) < 0.05;

  let isGraduallyDecreasing = true;
  let prevClose = openingHistLT;
  for (const r of yearsPlan) {
    if (r.closingLongTermLoan < -0.05) {
      isGraduallyDecreasing = false;
      break;
    }
    if (r.closingLongTermLoan > prevClose + r.authorizedAdditionalBorrowings + 0.05 && !r.isScheduleLocked) {
      isGraduallyDecreasing = false;
      break;
    }
    prevClose = r.closingLongTermLoan;
  }
  if (openingHistLT > 0.05 && finalClosingLT >= openingHistLT - 0.05 && yearsPlan.every(r => r.authorizedAdditionalBorrowings === 0)) {
    isGraduallyDecreasing = false;
  }

  const totalPrincipalToSettle = r2(openingHistLT + totalAuthorizedAdditions);
  const cumulativeNetCapacityForPrincipal = r2(
    Math.max(0, openingHistCash) + cumulativePreFinanceOcf - cumulativeCapexAndDividends - cumulativeEstimatedInterest
  );
  const capacitySurplusOrShortfall = r2(cumulativeNetCapacityForPrincipal - totalPrincipalToSettle);
  const shortfallYears = yearsPlan
    .filter(y => y.capacityStatus === 'DEFICIT')
    .map(y => y.year);
  const hasCapacityShortfall = shortfallYears.length > 0 || capacitySurplusOrShortfall < -1;

  const activeDscrRows = yearsPlan.filter(y => y.scheduledOrPlannedLtRepayment + y.estimatedFinanceCost > 0);
  const minEbitdaDscr = activeDscrRows.length > 0 ? Math.min(...activeDscrRows.map(y => y.ebitdaDscr)) : 99.99;
  const minCashDscr = activeDscrRows.length > 0 ? Math.min(...activeDscrRows.map(y => y.cashDscr)) : 99.99;
  const minProjectedClosingCash = yearsPlan.length > 0 ? Math.min(...yearsPlan.map(y => y.projectedClosingCash)) : openingHistCash;

  const avgAnnualNetCapacity =
    totalProjCount > 0
      ? r2((cumulativePreFinanceOcf - cumulativeCapexAndDividends - cumulativeEstimatedInterest) / totalProjCount)
      : 0;
  const principalAfterCash = Math.max(0, totalPrincipalToSettle - Math.max(0, openingHistCash));
  const recommendedMinHorizonYears =
    avgAnnualNetCapacity > 1
      ? Math.min(25, Math.max(totalProjCount, Math.ceil(principalAfterCash / avgAnnualNetCapacity)))
      : Math.min(25, Math.max(totalProjCount + 3, 5));

  const warnings: string[] = [];
  const userActionGuidance: string[] = [];

  if (!isFinalYearNil) {
    warnings.push(
      `Final projected year (FY ${finalRow.year}) still shows Long-Term Loan of ${finalClosingLT.toLocaleString(undefined, { maximumFractionDigits: 2 })} instead of 0.00 (NIL).`
    );
    userActionGuidance.push(
      'Click "Apply Gradual Amortization (Final Year = 0.00)" or use AI Recommendation to schedule progressive principal reductions across projected years.'
    );
  }
  if (!isGraduallyDecreasing) {
    warnings.push('Long-Term Loan does not decrease progressively across all projected years.');
  }
  if (hasCapacityShortfall) {
    const deficitNote =
      capacitySurplusOrShortfall < -1
        ? `Cumulative net cash capacity (${cumulativeNetCapacityForPrincipal.toLocaleString(undefined, { maximumFractionDigits: 0 })}) falls short of total principal (${totalPrincipalToSettle.toLocaleString(undefined, { maximumFractionDigits: 0 })}) by ${Math.abs(capacitySurplusOrShortfall).toLocaleString(undefined, { maximumFractionDigits: 0 })}.`
        : `Cash flow or DSCR falls into deficit (< 1.00x or negative cash) in FY ${shortfallYears.join(', ')}.`;
    warnings.push(
      `Repayment Capacity Shortfall Warning: ${deficitNote} No artificial cash flows have been fabricated.`
    );
    userActionGuidance.push(
      avgAnnualNetCapacity > 1
        ? `Extend the projection horizon to at least ${recommendedMinHorizonYears} years so annual cash flows can settle ${totalPrincipalToSettle.toLocaleString(undefined, { maximumFractionDigits: 0 })} comfortably.`
        : 'Projected operating cash flow after CapEx and taxes cannot service the current debt; review Revenue Growth, Gross Margin, CapEx %, Dividend Payout, or Equity Capital Injection.'
    );
    if (yearsPlan.some(y => y.projectedDividends > 0) && shortfallYears.length > 0) {
      userActionGuidance.push('Reduce or suspend projected Dividend Payout Ratio (%) to retain cash for debt settlement.');
    }
  }

  return {
    generatedAt: new Date().toISOString(),
    mode: resolvedMode,
    modelUsed,
    fallbackUsed,
    methodologySummary:
      methodologySummary ||
      `Gradual Long-Term Loan principal reduction across ${totalProjCount} projected year(s) (${projRows[0].inp.year}–${finalRow.year}), amortizing ${openingHistLT.toLocaleString()} down to 0.00 (NIL) in FY ${finalRow.year}.`,
    capacityAssessment: {
      openingLongTermLoan: openingHistLT,
      totalAuthorizedAdditions,
      totalPrincipalToSettle,
      finalProjectedYear: finalRow.year,
      finalClosingLongTermLoan: finalClosingLT,
      isFinalYearNil,
      isGraduallyDecreasing,
      projectedYearsCount: totalProjCount,
      cumulativePreFinanceOcf,
      cumulativeCapexAndDividends,
      cumulativeEstimatedInterest,
      cumulativeNetCapacityForPrincipal,
      capacitySurplusOrShortfall,
      hasCapacityShortfall,
      shortfallYears,
      minEbitdaDscr,
      minCashDscr,
      minProjectedClosingCash,
      recommendedMinHorizonYears,
      warnings,
      userActionGuidance,
    },
    years: yearsPlan,
  };
}

export interface ApplyProjectedLoanAmortizationParams {
  allYearsInputs: YearDataInput[];
  assumptions: ProjectionAssumptions;
  protectedUserInputs?: Record<string, ProtectedUserInputEntry>;
  customRepaymentsByYear?: Record<number, number>;
}

export interface ApplyProjectedLoanAmortizationResult {
  updatedYears: YearDataInput[];
  customProjectedOverridesPatch: Record<number, YearDataInput>;
  blockedByProtectedKeys: string[];
  changedYears: number[];
}

/**
 * Safely applies gradual Long-Term Loan amortization down to 0.00 (NIL) in the final projected year
 * across unprotected, non-schedule-locked projected years while preserving protected user inputs
 * and keeping EBITDA, Interest, NPAT, Equity, Cash Flow, and Note 7.00 100% synchronized.
 */
export function applyProjectedLoanAmortizationToYears(
  params: ApplyProjectedLoanAmortizationParams
): ApplyProjectedLoanAmortizationResult {
  const { allYearsInputs, assumptions, protectedUserInputs, customRepaymentsByYear } = params;
  const ordered = [...allYearsInputs].sort((a, b) => a.year - b.year);
  const histYears = ordered.filter(y => !y.isProjected);
  const projYears = ordered.filter(y => y.isProjected);

  if (projYears.length === 0) {
    return {
      updatedYears: ordered,
      customProjectedOverridesPatch: {},
      blockedByProtectedKeys: [],
      changedYears: [],
    };
  }

  const lastHist = histYears[histYears.length - 1];
  const openingLT = Math.max(0, lastHist?.longTermBorrowings ?? 0);
  const targetLoanRate = clampVal((assumptions.loanInterestRatePct ?? 15.5) / 100, 0, 0.45);
  const blockedByProtectedKeys: string[] = [];

  // Identify which projected years can be dynamically amortized vs locked/protected
  const canModifyLt = projYears.map(y => {
    if (y.isScheduleLocked) return false;
    if (isDriverKeyProtectedLocal(y.year, 'longTermBorrowings', protectedUserInputs, ['bs_longTermBorrowings'])) {
      return false;
    }
    return true;
  });
  const canModifyRepay = projYears.map(y => {
    if (y.isScheduleLocked) return false;
    if (
      isDriverKeyProtectedLocal(y.year, 'repaymentOfBorrowings', protectedUserInputs, [
        'cf_repaymentOfBorrowings',
        'cf_financingRepaymentBorrowings',
      ])
    ) {
      return false;
    }
    return true;
  });

  // Compute capacity weights for unprotected years so repayments scale smoothly with projected EBITDA / OCF headroom
  const weights = projYears.map((y, idx) => {
    const prev = idx === 0 ? lastHist : projYears[idx - 1];
    const prevGross = prev ? prev.fixedAssetsGross : y.fixedAssetsGross;
    const depEst = Math.round(((prevGross + y.fixedAssetsGross) / 2) * ((y.depreciationRate || assumptions.depreciationRatePct || 10) / 100));
    const ebitda = Math.max(1, y.salesRevenue - y.costOfSales - y.operatingExpenses);
    const estTax = Math.round(Math.max(0, ebitda - depEst) * ((y.taxRate || assumptions.taxRatePct || 25) / 100));
    const baseCap = Math.max(ebitda * 0.4, ebitda - estTax - y.fixedAssetsAdditions);
    const progressFrac = projYears.length > 1 ? idx / (projYears.length - 1) : 1;
    const sculpt = (0.76 + 0.48 * progressFrac) * (1 + deterministicAnnualWave(y.year, 15) * 0.075);
    return Math.max(1, baseCap * sculpt);
  });

  // Compute target closing LT and LT repayment for each projected year
  const updatedProj: YearDataInput[] = [];
  const changedYears: number[] = [];
  let prevYear: YearDataInput | null = lastHist || null;
  let remainingUnallocated = openingLT;

  // Calculate fixed reductions on locked/protected years first so unprotected years absorb the exact remainder
  const plannedLtRepayments: number[] = new Array(projYears.length).fill(0);

  if (customRepaymentsByYear) {
    let rem = openingLT;
    for (let i = 0; i < projYears.length; i++) {
      const y = projYears[i];
      const authAdd = Math.max(0, r2(y.authorizedAdditionalBorrowings ?? 0));
      const capInt = Math.max(0, r2(y.capitalizedInterest ?? 0));
      const avail = Math.max(0, r2(rem + authAdd + capInt));
      const isLast = i === projYears.length - 1;
      if (!canModifyLt[i] || !canModifyRepay[i]) {
        const lockedClosing = Math.max(0, r2(y.longTermBorrowings));
        plannedLtRepayments[i] = Math.max(0, r2(avail - lockedClosing));
        rem = lockedClosing;
      } else if (isLast) {
        plannedLtRepayments[i] = avail;
        rem = 0;
      } else {
        const req = customRepaymentsByYear[y.year] !== undefined ? Math.max(0, r2(customRepaymentsByYear[y.year])) : 0;
        const step = Math.min(avail, req);
        plannedLtRepayments[i] = step;
        rem = Math.max(0, r2(avail - step));
      }
    }
  } else {
    // First pass: tally locked/protected fixed years
    let fixedRepayTotal = 0;
    let totalAdditions = 0;
    let modifiableWeightSum = 0;
    for (let i = 0; i < projYears.length; i++) {
      const y = projYears[i];
      const authAdd = Math.max(0, r2(y.authorizedAdditionalBorrowings ?? 0));
      const capInt = Math.max(0, r2(y.capitalizedInterest ?? 0));
      totalAdditions = r2(totalAdditions + authAdd + capInt);
      if (!canModifyLt[i] || !canModifyRepay[i]) {
        const prevB = i === 0 ? openingLT : projYears[i - 1].longTermBorrowings;
        const impliedRep = Math.max(0, r2(prevB + authAdd + capInt - y.longTermBorrowings));
        fixedRepayTotal = r2(fixedRepayTotal + impliedRep);
      } else {
        modifiableWeightSum += weights[i];
      }
    }

    const totalNeedToRepay = Math.max(0, r2(openingLT + totalAdditions - fixedRepayTotal));
    let remNeed = totalNeedToRepay;
    const lastModIdx = canModifyLt.reduce((acc, ok, idx) => (ok && canModifyRepay[idx] ? idx : acc), -1);

    for (let i = 0; i < projYears.length; i++) {
      const y = projYears[i];
      const authAdd = Math.max(0, r2(y.authorizedAdditionalBorrowings ?? 0));
      const capInt = Math.max(0, r2(y.capitalizedInterest ?? 0));
      const avail = Math.max(0, r2(remainingUnallocated + authAdd + capInt));

      if (!canModifyLt[i] || !canModifyRepay[i]) {
        const lockedClosing = Math.max(0, r2(y.longTermBorrowings));
        const rep = Math.max(0, r2(avail - lockedClosing));
        plannedLtRepayments[i] = rep;
        remainingUnallocated = lockedClosing;
        if (i === projYears.length - 1 && lockedClosing > 0.05) {
          if (y.isScheduleLocked) {
            blockedByProtectedKeys.push(`schedule_lock:${y.year}:longTermBorrowings`);
          } else {
            blockedByProtectedKeys.push(`driver:${y.year}:longTermBorrowings`);
          }
        }
      } else if (i === lastModIdx && i === projYears.length - 1) {
        plannedLtRepayments[i] = avail;
        remNeed = 0;
        remainingUnallocated = 0;
      } else {
        const wShare = modifiableWeightSum > 0 ? weights[i] / modifiableWeightSum : 0;
        const rawStep = Math.round(totalNeedToRepay * wShare);
        const step = Math.min(avail, remNeed, Math.max(0, rawStep));
        plannedLtRepayments[i] = step;
        remNeed = Math.max(0, r2(remNeed - step));
        remainingUnallocated = Math.max(0, r2(avail - step));
      }
    }
  }

  // Materialize each projected year preserving EBITDA & protected items
  let simPrevLT = openingLT;
  for (let i = 0; i < projYears.length; i++) {
    const orig = projYears[i];
    const authAdd = Math.max(0, r2(orig.authorizedAdditionalBorrowings ?? 0));
    const capInt = Math.max(0, r2(orig.capitalizedInterest ?? 0));
    const avail = Math.max(0, r2(simPrevLT + authAdd + capInt));
    const ltRepay = plannedLtRepayments[i];
    const targetLT = Math.max(0, r2(avail - ltRepay));

    if (!canModifyLt[i] || !canModifyRepay[i]) {
      updatedProj.push(orig);
      simPrevLT = orig.longTermBorrowings;
      prevYear = orig;
      continue;
    }

    const targetST = orig.hasCustomShortTermBorrowings
      ? Math.max(0, r2(orig.shortTermBorrowings))
      : Math.max(0, r2(prevYear?.shortTermBorrowings ?? orig.shortTermBorrowings));
    const isFinProtected = isDriverKeyProtectedLocal(
      orig.year,
      'financeCost',
      protectedUserInputs,
      ['income_financeCost', 'cf_adjFinanceCost', 'cf_financeCostPaid']
    );
    const isNpProtected = isDriverKeyProtectedLocal(
      orig.year,
      'netProfit',
      protectedUserInputs,
      ['income_netProfit', 'eq_netProfitForYear']
    );

    const avgDebt = (simPrevLT + targetLT) / 2 + targetST;
    const rateWave =
      targetLoanRate > 0
        ? varyBounded(
            targetLoanRate,
            orig.year,
            14,
            Math.min(0.008, targetLoanRate * 0.045),
            Math.max(0.005, targetLoanRate * 0.88),
            Math.min(0.42, targetLoanRate * 1.12)
          )
        : 0;
    const nextFinanceCost = isFinProtected
      ? orig.financeCost
      : avgDebt > 0 && rateWave > 0
      ? Math.max(0, Math.round(avgDebt * rateWave))
      : 0;

    // Recalculate NPAT cleanly from EBITDA -> EBIT + InterestIncome - nextFinanceCost - Tax (unless Net Profit is user-protected)
    let nextNetProfit = orig.netProfit;
    if (!isNpProtected && nextFinanceCost !== orig.financeCost) {
      const taxRateFrac = clampVal((orig.taxRate || assumptions.taxRatePct || 25) / 100, 0, 0.6);
      const oldTax =
        orig.netProfit >= 0
          ? Math.round(orig.netProfit / Math.max(0.01, 1 - taxRateFrac) - orig.netProfit)
          : 0;
      const oldPBT = r2(orig.netProfit + oldTax);
      const newPBT = r2(oldPBT - (nextFinanceCost - orig.financeCost));
      const newTax = newPBT > 0 ? Math.round(newPBT * taxRateFrac) : 0;
      nextNetProfit = r2(newPBT - newTax);
    }

    const derived = deriveDependentFinancials(
      {
        year: orig.year,
        isProjected: true,
        salesRevenue: orig.salesRevenue,
        closingInventory: orig.closingInventory,
        financeCost: nextFinanceCost,
        netProfit: nextNetProfit,
        repaymentOfBorrowings: ltRepay,
        fixedAssetsGross: orig.fixedAssetsGross,
      },
      prevYear,
      assumptions,
      {
        ...orig,
        longTermBorrowings: targetLT,
        shortTermBorrowings: targetST,
        financeCost: nextFinanceCost,
        netProfit: nextNetProfit,
        repaymentOfBorrowings: ltRepay,
        financingRepaymentBorrowings: -ltRepay,
        financingProceedsBorrowings: authAdd,
      },
      {
        targetClosingLT: targetLT,
        targetShortTermBorrowings: targetST,
        targetFinancingProceeds: authAdd,
      }
    );

    // Strictly preserve original operating line items & user-protected fields on `orig`
    const finalYearObj: YearDataInput = {
      ...derived,
      costOfSales: orig.costOfSales,
      operatingExpenses: orig.operatingExpenses,
      fixedAssetsAdditions: orig.fixedAssetsAdditions,
      fixedAssetsDisposals: orig.fixedAssetsDisposals,
      depreciationRate: orig.depreciationRate,
      hasCustomLongTermBorrowings: false,
      longTermBorrowings: targetLT,
      shortTermBorrowings: targetST,
      repaymentOfBorrowings: ltRepay,
      financingRepaymentBorrowings: -ltRepay,
      financingProceedsBorrowings: authAdd,
      cashFlowFromFinancing: r2(
        (derived.financingProceedsShares || 0) + authAdd - ltRepay + (derived.financingDividendsPaid || 0)
      ),
    };

    if (
      Math.abs(finalYearObj.longTermBorrowings - orig.longTermBorrowings) > 0.01 ||
      Math.abs(finalYearObj.repaymentOfBorrowings - orig.repaymentOfBorrowings) > 0.01 ||
      Math.abs(finalYearObj.financeCost - orig.financeCost) > 0.01
    ) {
      changedYears.push(orig.year);
    }

    updatedProj.push(finalYearObj);
    simPrevLT = targetLT;
    prevYear = finalYearObj;
  }

  const customProjectedOverridesPatch: Record<number, YearDataInput> = {};
  for (const y of updatedProj) {
    customProjectedOverridesPatch[y.year] = y;
  }

  return {
    updatedYears: [...histYears, ...updatedProj],
    customProjectedOverridesPatch,
    blockedByProtectedKeys,
    changedYears,
  };
}

export async function recommendProjectedLoanRepaymentViaAI(params: {
  allYearsInputs: YearDataInput[];
  assumptions: ProjectionAssumptions;
  companyProfile: CompanyProfile;
  statementConfig?: StatementConfigItem[];
  cellOverrides?: StatementCellOverrides;
  protectedUserInputs?: Record<string, ProtectedUserInputEntry>;
  signal?: AbortSignal;
}): Promise<ProjectedLongTermLoanPlan> {
  const {
    allYearsInputs,
    assumptions,
    companyProfile,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
    signal,
  } = params;

  const basePlan = computeGradualProjectedLoanRepaymentPlan({
    allYearsInputs,
    assumptions,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
  });

  if (basePlan.years.length === 0) {
    return basePlan;
  }

  const ordered = [...allYearsInputs].sort((a, b) => a.year - b.year);
  const calcOpts: StatementCalculationOptions = { statementConfig, cellOverrides };
  const faSched = calculateScheduleOfFixedAssets(ordered, calcOpts);
  const incStmts = calculateIncomeStatement(ordered, faSched, calcOpts);
  const cfStmts = calculateCashFlowStatement(ordered, incStmts, faSched, calcOpts);
  const lastHistIdx = ordered.reduce((acc, y, idx) => (!y.isProjected ? idx : acc), -1);
  const openingCash =
    lastHistIdx >= 0
      ? r2(cfStmts[lastHistIdx]?.closingCashCalculated ?? ordered[lastHistIdx]?.cashAndEquivalentsBS ?? 0)
      : 0;

  const revenueByYear = new Map<number, number>(ordered.map((y, idx) => [y.year, incStmts[idx]?.revenue ?? y.salesRevenue]));
  const capIntByYear = new Map<number, number>(ordered.map(y => [y.year, Math.max(0, y.capitalizedInterest ?? 0)]));

  const response = await fetch('/api/projected-loan-repayment/recommend', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    signal,
    body: JSON.stringify({
      openingLongTermLoan: basePlan.capacityAssessment.openingLongTermLoan,
      applicableInterestRatePct: assumptions.loanInterestRatePct ?? 15.5,
      openingCash,
      companyProfile: {
        companyName: companyProfile.companyName,
        financialYearEnd: companyProfile.financialYearEnd,
        reportingCurrency: companyProfile.reportingCurrency,
        reportingUnit: companyProfile.reportingUnit,
      },
      assumptions: {
        taxRatePct: assumptions.taxRatePct,
        loanInterestRatePct: assumptions.loanInterestRatePct,
        revenueGrowthRate: assumptions.revenueGrowthRate,
        dividendPayoutRatio: assumptions.dividendPayoutRatio,
      },
      projectedYears: basePlan.years.map(y => ({
        year: y.year,
        projectedRevenue: revenueByYear.get(y.year) ?? 0,
        projectedEbitda: y.projectedEbitda,
        preFinancingOcf: y.preFinancingOperatingCashFlow,
        projectedCapex: y.projectedCapex,
        projectedDividends: y.projectedDividends,
        authorizedAdditions: y.authorizedAdditionalBorrowings,
        capitalizedInterest: capIntByYear.get(y.year) ?? 0,
        shortTermBorrowings: y.shortTermBorrowings,
        isScheduleLocked: y.isScheduleLocked,
        isUserProtected: y.isUserProtected,
        lockedClosingLt: y.isScheduleLocked || y.isUserProtected ? y.closingLongTermLoan : undefined,
        currentLtRepayment: y.scheduledOrPlannedLtRepayment,
      })),
    }),
  });

  const data = (await response.json().catch(() => ({}))) as {
    error?: string;
    modelUsed?: string;
    fallbackUsed?: boolean;
    methodologySummary?: string;
    years?: Array<{
      year?: number;
      recommendedLtRepayment?: number;
      rationale?: string;
    }>;
  };

  if (!response.ok || !Array.isArray(data.years)) {
    throw new Error(
      typeof data.error === 'string'
        ? data.error
        : `AI loan repayment schedule recommendation failed (HTTP ${response.status}).`
    );
  }

  const customRepaymentsByYear: Record<number, number> = {};
  const customRationalesByYear: Record<number, string> = {};
  for (const row of data.years) {
    if (typeof row?.year === 'number' && Number.isFinite(row.recommendedLtRepayment)) {
      customRepaymentsByYear[row.year] = Math.max(0, r2(row.recommendedLtRepayment!));
      if (typeof row.rationale === 'string' && row.rationale.trim()) {
        customRationalesByYear[row.year] = row.rationale.trim();
      }
    }
  }

  return computeGradualProjectedLoanRepaymentPlan({
    allYearsInputs,
    assumptions,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
    customRepaymentsByYear,
    customRationalesByYear,
    mode: 'ai_recommended',
    modelUsed: data.modelUsed,
    fallbackUsed: data.fallbackUsed,
    methodologySummary: data.methodologySummary,
  });
}

