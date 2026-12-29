/**
 * Financial Types & Data Contracts for Financials with Tuhin
 * Section 76 Compliant Architecture
 */

export type EntityType = 
  | 'manufacturing'
  | 'trading'
  | 'service'
  | 'banking_conventional'
  | 'banking_islamic'
  | 'nbfi'
  | 'real_estate'
  | 'healthcare'
  | 'education'
  | 'ngo';

export type OwnershipType =
  | 'proprietorship'
  | 'partnership'
  | 'limited_company'
  | 'public_limited_company';

export interface PartnerAccountConfig {
  id: string;
  name: string;
  profitSharePct: number;
}

export type AccountingFramework = 'IFRS' | 'US_GAAP' | 'LOCAL_GAAP';

export type CurrencySymbol = '$' | '€' | '£' | '৳' | 'AED' | '₹' | '¥';

export type MultiplierUnit = 'Units' | 'Thousands' | 'Millions' | 'Billions';

export type InputMode = 'manual' | 'automatic';

export type FinancialYearEndOption = 'June 30' | 'December 31';

export interface CompanyProfile {
  companyName: string;
  tradingName?: string;
  registrationNumber: string;
  taxId: string;
  registeredAddress: string;
  reportingCurrency: CurrencySymbol;
  reportingUnit: MultiplierUnit;
  entityType: EntityType;
  ownershipType?: OwnershipType;
  partners?: PartnerAccountConfig[];
  accountingFramework: AccountingFramework;
  financialYearEnd: string; // "June 30" or "December 31"
  auditorName: string;
  preparedBy: string; // "Tuhin Akbar, Lead Financial Architect"
}

export type PrimaryDriverKey = 
  | 'salesRevenue'
  | 'closingInventory'
  | 'financeCost'
  | 'netProfit'
  | 'repaymentOfBorrowings'
  | 'fixedAssetsGross';

export interface DriverAutoFillConfig {
  driver: PrimaryDriverKey;
  baseYear: number;
  baseValue: number;
  isActive: boolean;
  growthRatePct?: number;
  description?: string;
}

export type AutoFillConfigs = Partial<Record<PrimaryDriverKey, DriverAutoFillConfig>>;

export interface YearDataInput {
  year: number;
  isProjected: boolean;
  
  // THE SIX PRIMARY FINANCIAL INPUT DRIVERS (Section 76 Core Architecture)
  salesRevenue: number;          // 1. Sales Revenue
  closingInventory: number;      // 2. Closing Inventory
  financeCost: number;           // 3. Finance Cost
  netProfit: number;             // 4. Net Profit After Tax
  repaymentOfBorrowings: number; // 5. Repayment from Borrowings and Financing
  fixedAssetsGross: number;      // 6. Fixed Assets (Gross Asset Base)
  
  // Directly entered financing cash flow total (retained for Section 76.3 compliance)
  cashFlowFromFinancing: number;
  fixedAssetsAdditions: number;
  fixedAssetsDisposals: number;
  depreciationRate: number; // in percentage e.g. 10
  
  // Working Capital & Operating Inputs
  costOfSales: number;
  operatingExpenses: number;
  taxRate: number; // percentage e.g. 25
  tradeReceivables: number;
  otherReceivables: number;
  tradePayables: number;
  otherPayables: number;
  
  // Cash & Balance Sheet Inputs
  cashAndEquivalentsBS: number; // Stated in Balance Sheet
  otherCurrentAssets: number;
  intangibleAssets: number;
  otherNonCurrentAssets: number;
  shortTermBorrowings: number;
  longTermBorrowings: number;
  hasCustomLongTermBorrowings?: boolean;
  hasCustomShortTermBorrowings?: boolean;
  shareCapital: number;
  retainedEarningsOpening?: number;
  reservesOpening?: number;
  dividendsPaid: number;
  
  // Sector-specific inputs
  bankingDeposits?: number;
  bankingLoansAndAdvances?: number;
  islamicFinancingAssets?: number;
  mudarabaDeposits?: number;

  // Ownership-specific capital & equity inputs (backward compatible optional fields)
  partnerCapitalContributions?: Record<string, number>;
  partnerDrawings?: Record<string, number>;
  authorizedCapital?: number;
  issuedCapital?: number;
  paidUpCapital?: number;
  sharePremium?: number;

  // Optional Financing detailed breakdown (if user enters them)
  financingProceedsShares?: number;
  financingProceedsBorrowings?: number;
  financingRepaymentBorrowings?: number;
  financingDividendsPaid?: number;
  financingLeasePaid?: number;

  // Repayment Schedule lock metadata (ensures exact extracted Principal & Finance Cost remain untouched)
  isScheduleLocked?: boolean;
  schedulePrincipalLocked?: number;
  scheduleFinanceCostLocked?: number;
  isScheduleDerivedLoanLedger?: boolean;

  // Date-wise Loan Recognition & Roll-Forward Tracking (Req A-K)
  loanOpeningBalance?: number;
  actualAdditionalDisbursements?: number;
  actualPrincipalRepayments?: number;
  authorizedAdditionalBorrowings?: number;
  preEffectiveFinanceCost?: number;
  preEffectivePrincipalRepayment?: number;
  preEffectiveActualDisbursements?: number;
  preEffectiveActualPrincipalRepayments?: number;
  postEffectivePrincipalRepayment?: number;
  postEffectiveFinanceCost?: number;
  capitalizedInterest?: number;

  // Uploaded Excel Financial Statement lock metadata
  isUploadedExcelData?: boolean;
}

export interface FixedAssetCategory {
  name: string;
  costOpening: number;
  additions: number;
  disposals: number;
  costClosing: number;
  depOpening: number;
  depCharge: number;
  depDisposals: number;
  depClosing: number;
  netBookValue: number;
  depRate: number;
}

export interface ScheduleOfFixedAssetsYear {
  year: number;
  isProjected: boolean;
  categories: FixedAssetCategory[];
  allCategories?: FixedAssetCategory[];
  totalCostOpening: number;
  totalAdditions: number;
  totalDisposals: number;
  totalCostClosing: number;
  totalDepOpening: number;
  totalDepCharge: number;
  totalDepDisposals: number;
  totalDepClosing: number;
  totalNetBookValue: number;
}

export interface IncomeStatementYear {
  year: number;
  isProjected: boolean;
  revenue: number;
  costOfSales: number;
  grossProfit: number;
  operatingExpenses: number;
  depreciationExpense: number;
  operatingProfit: number; // EBIT
  interestIncome: number;
  financeCost: number; // Mandatory user entered
  profitBeforeTax: number; // EBT
  taxExpense: number;
  netProfit: number; // Net Profit after Tax
}

export interface BalanceSheetYear {
  year: number;
  isProjected: boolean;
  
  // Assets
  cashAndEquivalents: number;
  tradeReceivables: number;
  otherReceivables: number;
  closingInventory: number;
  otherCurrentAssets: number;
  totalCurrentAssets: number;
  
  propertyPlantEquipment: number; // NBV from Schedule
  intangibleAssets: number;
  otherNonCurrentAssets: number;
  totalNonCurrentAssets: number;
  totalAssets: number;
  
  // Liabilities
  tradePayables: number;
  otherPayables: number;
  shortTermBorrowings: number;
  currentTaxPayable: number;
  totalCurrentLiabilities: number;
  
  longTermBorrowings: number;
  totalNonCurrentLiabilities: number;
  totalLiabilities: number;
  
  // Equity
  shareCapital: number;
  retainedEarnings: number;
  reserves: number;
  totalEquity: number;
  
  totalLiabilitiesAndEquity: number;
  balanceCheck: number; // totalAssets - totalLiabilitiesAndEquity
}

export interface CashFlowStatementYear {
  year: number;
  isProjected: boolean;
  
  // A. Operating Activities (Indirect Method)
  profitBeforeTax: number;
  adjDepreciation: number;
  adjAmortization: number;
  adjFinanceCost: number;
  adjInterestIncome: number;
  adjLossGainDisposal: number;
  operatingProfitBeforeWC: number;
  
  changeInInventory: number;
  changeInReceivables: number;
  changeInOtherReceivables: number;
  changeInOtherCA?: number;
  changeInPayables: number;
  changeInOtherPayables: number;
  cashGeneratedFromOperations: number;
  
  incomeTaxPaid: number;
  financeCostPaid: number;
  netCashFromOperating: number;
  
  // B. Investing Activities
  purchasePPE: number;
  salePPE: number;
  purchaseIntangibles: number;
  interestReceived: number;
  dividendsReceived: number;
  netCashFromInvesting: number;
  
  // C. Financing Activities (User Directly Entered preserved)
  directlyEnteredFinancingCashFlow: number; // Mandatory user-entered
  financingProceedsShares: number;
  financingProceedsBorrowings: number;
  financingRepaymentBorrowings: number;
  repaymentOfBorrowings: number; // Repayment of Borrowings & Financing (Cash outflow)
  financingDividendsPaid: number;
  netCashFromFinancing: number;
  isFinancingBreakdownComplete: boolean;
  
  // D. Net Increase / Decrease in Cash & Reconciliation
  netChangeInCash: number;
  openingCash: number;
  closingCashCalculated: number;
  balanceSheetCash: number;
  reconciliationDifference: number; // closingCashCalculated - balanceSheetCash
  reconciliationStatus: 'RECONCILED' | 'VARIANCE_IDENTIFIED';
  reconciliationExplanation?: string;
}

export interface EquityStatementYear {
  year: number;
  isProjected: boolean;
  openingShareCapital: number;
  shareCapitalIssued: number;
  closingShareCapital: number;
  
  openingRetainedEarnings: number;
  netProfitForYear: number;
  dividendsPaid: number;
  closingRetainedEarnings: number;
  
  openingReserves: number;
  otherComprehensiveIncome: number;
  closingReserves: number;
  
  totalOpeningEquity: number;
  totalClosingEquity: number;
}

export interface FinancialNoteItem {
  noteNumber: number;
  title: string;
  category: string;
  textDescription: string;
  tableData?: {
    headers: string[];
    rows: { label: string; values: (string | number)[]; isCustom?: boolean }[];
    totalRow?: { label: string; values: (string | number)[] };
  };
}

export interface StatementConfigItem {
  id: string;
  statement: 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets';
  section: string;
  label: string;
  isMandatory: boolean;
  isVisible: boolean;
  order: number;
  isCustom?: boolean;
  customValues?: Record<number, number>;
  sign?: 'positive' | 'negative';
}

export interface ProjectionAssumptions {
  historicalYearsCount: number; // default 3
  projectedYearsCount: number; // default 15
  selectedHistoricalYears?: number[]; // individual previous years selected by user
  selectedProjectedYears?: number[]; // individual projected years selected by user
  revenueGrowthRate: number; // % e.g. 8.5
  grossMarginPct: number; // % e.g. 38.0
  opexPctOfRevenue: number; // % e.g. 17.5
  taxRatePct: number; // % e.g. 25.0
  capexPctOfRevenue: number; // % e.g. 6.2
  depreciationRatePct: number; // % e.g. 10.0
  receivableDays: number; // DSO e.g. 45
  inventoryDays: number; // DIO e.g. 60
  payableDays: number; // DPO e.g. 42
  dividendPayoutRatio: number; // % e.g. 30
  projectedFinancingCashFlowGrowth: number; // % e.g. -4% (deleveraging)
  loanInterestRatePct?: number; // % p.a. default 15.50
}

export type StatementCellOverrides = Record<string, Record<number, number>>;
export type StatementLabelOverrides = Record<string, string>;

export type StatementFormatMode = 'section76' | 'previous_format' | 'projected_format';

export interface FinancialValidationIssue {
  id: string;
  year?: number;
  severity: 'error' | 'warning' | 'info';
  title: string;
  message: string;
}

// ---------------- PREVIOUS FINANCIALS FORMAT (Exact PDF Compliance) ---------------- //
export interface PreviousFormatYearData {
  year: number;
  dateLabel: string; // e.g. "31.12.2023"

  // Statement of Financial Position
  fixedAssetsWDV: number;
  intangibleAssets?: number;
  otherNonCurrentAssets?: number;
  advancesDepositsPrepayments: number;
  otherReceivablesOnly?: number;
  otherCurrentAssets?: number;
  stockAndStores: number; // exact closingInventory
  billsReceivable: number;
  cashAndCashEquivalents: number;
  totalCurrentAssets: number;
  totalAssetsTaka: number;

  openingCapital: number;
  netProfitForYear: number; // exact netProfit
  capitalSubtotal: number;
  drawings: number;
  capitalAfterDrawings: number;
  longTermLoan?: number;
  forExpenses: number;
  accountsPayable: number;
  shortTermLoan: number;
  provisionForTaxation: number;
  totalCurrentLiabilities: number;
  totalCapitalAndLiabilities: number;

  // Statement of Comprehensive Income
  sales: number; // exact salesRevenue
  costOfGoodsSold: number;
  grossProfit: number;
  salaryAndAllowances: number;
  telephoneAndMobileBill: number;
  postageAndCourier: number;
  electricCharges: number;
  entertainment: number;
  printingAndStationery: number;
  generalExpenses: number;
  licenceAndRenewals: number;
  auditAndProfessionalFee: number;
  travellingAndConveyance: number;
  newspaperAndPeriodicals: number;
  sellingExp: number;
  depreciation: number;
  adminAndSellingTotal: number;
  netOperatingProfit: number;
  otherIncome: number;
  operatingSubtotal: number;
  financialExp: number; // exact financeCost
  incomeTaxProvision: number;
  netProfitAfterIncomeTax: number; // exact netProfit

  // Statement of Cash Flows
  cfNetIncome: number;
  cfDepreciation: number;
  cfAmortization?: number;
  cfChangeInCurrentAssets: number;
  cfChangeInCWIP: number;
  cfChangeInCurrentLiabilities: number;
  cfNetCashOperating: number;
  cfAcquisitionPPE: number;
  cfDisposalIntangible: number;
  cfDividendsReceived?: number;
  cfNetCashInvesting: number;
  cfDrawings: number;
  cfFinancingProceedsShares?: number;
  cfFinancingProceedsBorrowings?: number;
  cfRepaymentOfBorrowings: number; // exact repaymentOfBorrowings (reflected cleanly)
  cfOpeningBalance: number;
  cfNetCashFinancing: number;
  cfNetIncreaseCash: number;
  cfCashBeginning: number;
  cfCashEnding: number;

  // Statement of Changes in Equity
  eqOpeningShareCapital: number;
  eqShareCapitalIssued: number;
  eqClosingShareCapital: number;
  eqOpeningRetainedEarnings: number;
  eqNetProfitForYear: number;
  eqDividendsPaid: number;
  eqClosingRetainedEarnings: number;
  eqOpeningReserves?: number;
  eqOtherComprehensiveIncome?: number;
  eqClosingReserves: number;
  eqTotalClosingEquity: number;

  // 1.00 Fixed Assets Schedule
  faOpening: number;
  faAddition: number;
  faDisposal: number;
  faTotal: number;
  faRatePct: number;
  faDepreciationCharged: number;
  faWDV: number;
  faGrossAssetBase: number; // exact fixedAssetsGross
  faSchedule?: ScheduleOfFixedAssetsYear;
}

export interface PreviousComparativePair {
  id: string;           // e.g. "2023_2024"
  label: string;        // e.g. "2023 & 2024"
  earlierYear: number;  // e.g. 2023
  laterYear: number;    // e.g. 2024
  data: PreviousFormatYearData[]; // [laterYearData, earlierYearData] descending
}

// ---------------- PROJECTED FINANCIALS FORMAT (Exact PDF Compliance) ---------------- //
export interface ProjectedFormatYearData {
  year: number;

  // Statement of Financial Position
  propertyPlantEquipments: number; // Schedule-A WDV
  intangibleAssets?: number;
  otherNonCurrentAssets?: number;
  totalNonCurrentAssets?: number;
  inventories: number; // Note 3.00 (exact closingInventory)
  tradeAndOtherReceivables: number; // Note 4.00
  advanceDepositPrepayments: number; // Note 5.00
  otherReceivablesOnly?: number;
  otherCurrentAssets?: number;
  cashAndCashEquivalents: number; // Note 6.00
  totalCurrentAssets: number;
  totalAssets: number;

  capital: number;
  additionalCapital: number;
  profitDuringYear: number; // exact netProfit
  equitySubtotal: number;
  drawings: number;
  closingCapital: number;

  longTermLoan: number; // Note 7.00
  tradeAndOtherPayables: number; // Note 8.00
  provisionsForTax: number; // Note 9.00
  shortTermLoan: number; // Note 10.00
  liabilitiesForExp: number;
  totalCurrentLiabilities: number;
  totalEquityAndLiabilities: number;

  // Statement of Profit or Loss & Other Comprehensive Income
  sales: number; // exact salesRevenue
  costOfGoodsSold: number; // Note 11.00
  grossProfit: number;
  othersIncome: number;
  grossProfitWithOtherIncome: number;
  adminAndSellingExpenses: number; // Note 12.00
  totalOperatingProfit: number;
  financialExpenses: number; // Note 13.00 (exact financeCost)
  netProfitBeforeTax: number;
  provisionForIncomeTax: number;
  netProfitAfterTax: number; // exact netProfit

  // Statement of Cash Flows
  cfNetIncome: number;
  cfChangeInventory: number;
  cfChangeReceivables: number;
  cfChangeAdvanceDeposit: number;
  cfChangeCurrentAssets: number;
  cfChangeCurrentLiabilities: number;
  cfChangeTradePayables: number;
  cfChangeProvisionsTax: number;
  cfChangeLiabilitiesExp: number;
  cfDepreciation: number;
  cfAmortization?: number;
  cfNetCashOperating: number;

  cfSalePPE: number;
  cfInvestingCapitalInflow: number;
  cfPreliminaryExpenses: number;
  cfPurchasePPE: number;
  cfPurchaseIntangibles?: number;
  cfPurchaseInvestment: number;
  cfDividendsReceived?: number;
  cfNetCashInvesting: number;

  cfLoanReceived: number; // Net debt inflow / (-repaymentOfBorrowings)
  cfAdditionalCapital: number;
  cfIssuanceOfDebt: number;
  cfDividendsToStockholders: number;
  cfDrawingsOutflow: number;
  cfRedeemLongTermDebt: number;
  cfIssuanceBondsPayable: number;
  cfNetCashFinancing: number;

  cfNetCashIncrease: number;
  cfOpeningCash: number;
  cfClosingCash: number;

  // Notes Breakdown (Notes 3.00 - 13.00)
  note4ReceivablesOpening: number;
  note4ReceivablesAdded: number;
  note4ReceivablesReceived: number;
  note5AdvanceOpening: number;
  note5AdvanceAdded: number;
  note5AdvanceAdjusted: number;
  note8PayablesOpening: number;
  note8PayablesAdded: number;
  note8PayablesPaid: number;
  note9TaxOpening: number;
  note9TaxAdded: number;
  note9TaxAdjusted: number;
  note11OpeningStock: number;
  note11Purchase: number;
  note11ClosingStock: number;
  note11LabourWages: number;
  note11ElectricityBill: number;
  note11CarriageInward: number;
  note11OtherDirectExpenses: number;
  note11DirectExpensesTotal: number;

  // Schedule-A PPE
  schedOpeningBalance: number;
  schedAddition: number;
  schedDisposals: number;
  schedBalanceClosing: number;
  schedRatePct: number;
  schedDepreciation: number;
  schedWDV: number;
  schedGrossAssetBase: number; // exact fixedAssetsGross
  faSchedule?: ScheduleOfFixedAssetsYear;

  // Optional Note 7.00 Long-Term Loan Roll-Forward breakdown
  note7LoanOpening?: number;
  note7LoanAdded?: number;
  note7CapitalizedInterest?: number;
  note7LoanRepaid?: number;
}

// ---------------- REPAYMENT SCHEDULE INTEGRATION & DEBT SERVICING TYPES ---------------- //
export interface RepaymentInstallmentRow {
  id: string;
  installmentNo: number;
  eventType: string;
  emiDateRaw: string;
  emiDateISO: string;
  financialYear: number;
  instPrincipal: number;
  instProfit: number;
  gestationPayment: number;
  overdueGestation: number;
  overdueProfit: number;
  balance: number;
  totalInstallment: number;
  isDisbursement?: boolean;
  facilityId?: string;
  facilityName?: string;
  isPreEffectiveDate?: boolean;
}

export interface RepaymentScheduleMetadata {
  sourceFileName: string;
  parserMethod: 'pdf-text' | 'excel' | 'csv' | 'gemini-ocr' | 'manual-paste' | 'ababil-reference' | 'generated';
  originalLoanAmount?: number;
  openingOutstandingPrincipal?: number;
  rescheduledPrincipal?: number;
  investmentMade?: number;
  interval?: string;
  numberOfInstallments?: number;
  gestationPeriod?: string;
  disbursementDate?: string;
  effectiveDate?: string;
  effectiveDateISO?: string;
  firstInstallmentDate?: string;
  expiryDate?: string;
  lastInstallmentMinimized?: string;
  preparedByNote?: string;
  annualProfitRatePct?: number;
  impliedAnnualProfitRatePct?: number;
  interestBasisDetected?: 'Actual/360' | 'Actual/365' | 'Periodic';
  statedTotalPrincipal?: number;
  statedTotalProfit?: number;
  facilityId?: string;
  facilityName?: string;
  dateFormatDetected: 'DD/MM/YYYY' | 'MM/DD/YYYY' | 'YYYY-MM-DD' | 'EXCEL_SERIAL';
  uploadedAt: string;
  isDefaultAttachedSchedule?: boolean;
}

export interface RepaymentScheduleMissingField {
  key:
    | 'disbursementDate'
    | 'investmentMade'
    | 'openingOutstandingPrincipal'
    | 'firstInstallmentDate'
    | 'expiryDate'
    | 'interval'
    | 'originalLoanAmount'
    | 'principalSchedule';
  label: string;
  severity: 'missing' | 'ambiguous';
  message: string;
  extractedValue?: string | number;
  suggestedFix?: string;
}

export interface LoanFacilitySchedule {
  facilityId: string;
  facilityName: string;
  metadata: RepaymentScheduleMetadata;
  rows: RepaymentInstallmentRow[];
  annualSummaries: AnnualRepaymentSummary[];
  grandTotalPrincipal: number;
  grandTotalProfit: number;
  grandTotalDebtService: number;
  openingPrincipal: number;
  closingBalance: number;
  effectiveDateISO?: string;
  effectiveFinancialYear?: number;
  preEffectiveDateRowsCount: number;
  missingOrAmbiguousFields: RepaymentScheduleMissingField[];
}

export interface AnnualRepaymentSummary {
  financialYear: number;
  fyStartDateISO?: string;
  fyEndDateISO?: string;
  periodLabel?: string;
  installmentCount: number;
  totalPrincipal: number; // Exact sum of Inst. Principal -> Repayment from Borrowings and Financing
  totalProfit: number; // Exact sum of Inst. Profit -> Finance Cost
  totalGestationPayment?: number;
  totalOverdueGestation?: number;
  totalOverdueProfit?: number;
  totalDebtService: number;
  disbursementAmount: number;
  closingBalance: number;
  isSelectedInModel: boolean;
}

export interface ParsedRepaymentSchedule {
  metadata: RepaymentScheduleMetadata;
  rows: RepaymentInstallmentRow[];
  annualSummaries: AnnualRepaymentSummary[];
  grandTotalPrincipal: number;
  grandTotalProfit: number;
  grandTotalGestationPayment?: number;
  grandTotalOverdueGestation?: number;
  grandTotalOverdueProfit?: number;
  grandTotalDebtService: number;
  closingBalance?: number;
  financialYearEnd?: FinancialYearEndOption;
  selectedHorizonTotals?: {
    principal: number;
    profit: number;
    debtService: number;
    installmentCount: number;
    coveredYears: number[];
    outOfHorizonYears: number[];
    outOfHorizonRowCount: number;
    outOfHorizonPrincipal: number;
    outOfHorizonProfit: number;
  };
  validationErrors: string[];
  validationWarnings: string[];
  isValid: boolean;
  facilities?: LoanFacilitySchedule[];
  preEffectiveDateRowsCount?: number;
  includePreEffectiveRows?: boolean;
  missingOrAmbiguousFields?: RepaymentScheduleMissingField[];
  aiPeriodAnalysis?: AIPeriodWiseScheduleAnalysis;
}

export interface AIPeriodWiseAllocationYear {
  financialYear: number;
  fyStartDateISO: string;
  fyEndDateISO: string;
  periodLabel: string;
  installmentCount: number;
  firstPaymentDateISO?: string;
  lastPaymentDateISO?: string;
  cumulativeInstPrincipal: number; // Mapped to Repayment of Borrowings & Financing
  cumulativeInstProfit: number; // Mapped to Financial Expenses
  closingBalance: number;
  reasoning?: string;
}

export interface AIPeriodWiseScheduleAnalysis {
  analyzedAt: string;
  modelUsed: string;
  fallbackUsed?: boolean;
  attemptsCount?: number;
  financialYearEnd: FinancialYearEndOption;
  rowsSignature: string;
  methodologySummary: string;
  boundaryVerified: boolean;
  preEffectiveExcludedCount: number;
  grandTotalPrincipal: number;
  grandTotalProfit: number;
  periodAllocations: AIPeriodWiseAllocationYear[];
  validationWarnings?: string[];
}

// ---------------- COMPREHENSIVE DATE-WISE LOAN RECOGNITION, ROLL-FORWARD & AUDIT TYPES ---------------- //
export type ReschedulingTimingClassification =
  | 'historical_fy'
  | 'first_projected_fy'
  | 'subsequent_projected_fy'
  | 'none';

export interface ReschedulingDateReconciliation {
  effectiveDateRaw?: string;
  effectiveDateISO?: string;
  effectiveFinancialYear?: number;
  timingClassification: ReschedulingTimingClassification;
  openingPrincipalBeforeRescheduling: number;
  actualAdditionalDisbursementsBeforeRescheduling: number;
  actualPrincipalRepaymentsBeforeRescheduling: number;
  calculatedOutstandingPrincipal: number;
  scheduleRescheduledPrincipal: number;
  verifiedRescheduledPrincipal: number;
  difference: number;
  hasDiscrepancy: boolean;
  userVerifiedOverride?: boolean;
  applicableInterestRatePct?: number;
  interestRateSource?: 'user_override' | 'schedule_header' | 'schedule_implied' | 'model_assumption';
  preEffectiveDays?: number;
  isMidYearEffective?: boolean;
  preReschedulingAccruedInterest?: number;
}

export interface LoanRollForwardYear {
  year: number;
  isProjected: boolean;
  fyStartDateISO: string;
  fyEndDateISO: string;
  isReschedulingEffectiveYear: boolean;
  openingLongTermLoan: number;
  additionalBorrowings: number;
  actualAdditionalDisbursements: number;
  authorizedAdditionalBorrowings: number;
  principalRepayment: number;
  actualPrincipalRepayment: number;
  scheduledPrincipalRepayment: number;
  closingLongTermLoan: number;
  statementClosingLongTermLoan: number;
  financeCost: number;
  scheduledProfit: number;
  preEffectiveFinanceCost: number;
  capitalizedInterest?: number;
  totalAnnualInstallment: number;
  hasNegativeClosingError: boolean;
  continuityGapFromPriorClosing: number;
  installmentCount: number;
  facilityBreakdown?: {
    facilityId: string;
    facilityName: string;
    opening: number;
    principal: number;
    profit: number;
    closing: number;
  }[];
}

export interface FinalZeroBalanceValidation {
  verifiedOpeningRescheduledPrincipal: number;
  authorizedPostEffectiveBorrowings: number;
  cumulativeScheduledPrincipalRepaid: number;
  expectedFinalClosingPrincipal: number;
  actualFinalProjectedClosingLoan: number;
  variance: number;
  isZeroBalanced: boolean;
  status: 'EXACT_ZERO' | 'SHORTFALL' | 'EXCESS' | 'NO_SCHEDULE';
  firstDiscrepancyYear?: number;
  discrepancyExplanation?: string;
}

export interface MandatoryLoanChecklistItem {
  id: number;
  code: string;
  label: string;
  passed: boolean;
  severity: 'pass' | 'warning' | 'fail';
  detail: string;
}

export interface LoanIntegrationReport {
  financialYearEnd: string;
  hasSchedule: boolean;
  isScheduleImplemented: boolean;
  facilityCount: number;
  reconciliation: ReschedulingDateReconciliation;
  rollForwardYears: LoanRollForwardYear[];
  finalZeroBalance: FinalZeroBalanceValidation;
  checklist: MandatoryLoanChecklistItem[];
  allPassed: boolean;
  failCount: number;
  warningCount: number;
}

export interface LoanUserVerificationOverrides {
  disbursementDateRaw?: string;
  originalLoanAmount?: number;
  openingOutstandingPrincipal?: number;
  rescheduledPrincipal?: number;
  firstInstallmentDateRaw?: string;
  expiryDateRaw?: string;
  interval?: string;
  applicableInterestRatePct?: number;
  alignCustomHistoricalToSchedule?: boolean;
  includePreEffectiveRows?: boolean;
  verifiedRescheduledPrincipalOverride?: number;
  authorizedAdditionalBorrowingsByYear?: Record<number, number>;
  historicalOpeningLoanYear1?: number;
  historicalMovementsByYear?: Record<
    number,
    { actualAdditionalDisbursements?: number; actualPrincipalRepayments?: number }
  >;
}

export interface DebtServiceCoverageYear {
  year: number;
  isProjected: boolean;
  scheduledPrincipal: number;
  scheduledFinanceCost: number;
  totalDebtService: number;
  ebitda: number;
  operatingCashFlowBeforeFinance: number;
  ebitdaDscr: number;
  cashDscr: number;
  interestCoverage: number;
  closingCash: number;
  netCashAfterDebtService: number;
  isScheduleCovered: boolean;
  capacityStatus: 'STRONG' | 'ADEQUATE' | 'TIGHT' | 'DEFICIT';
  reschedulingContext?: string;
}

export interface RepaymentScheduleSnapshot {
  capturedAt: string;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  autoFillConfigs: AutoFillConfigs;
  companyProfile: CompanyProfile;
  cellOverrides: StatementCellOverrides;
}

// ---------------- CHARTERED ACCOUNTANCY AUDIT & INSTANT RECTIFICATION TYPES ---------------- //
export type AuditFindingSeverity = 'critical' | 'warning' | 'advisory' | 'info';

export type AuditFindingCategory =
  | 'Double-Entry & Mathematical Integrity'
  | 'Cash Flow & Liquidity Reconciliation'
  | 'Fixed Assets & Equity Continuity'
  | 'Loan Rescheduling & Debt Servicing'
  | 'Financial Proportions & Realism'
  | 'Statutory & Case Disclosures';

export type AuditRectificationActionId =
  | 'CLEAR_BS_OVERRIDES'
  | 'SYNC_CF_CASH_TIE'
  | 'SYNC_EQUITY_CONTINUITY'
  | 'SYNC_FA_ROLLFORWARD'
  | 'CLEAR_INCOME_OVERRIDES'
  | 'ALIGN_FINANCE_COST_TO_LOAN_RATE'
  | 'RESTORE_SCHEDULE_LOCK'
  | 'ZERO_FIRST_PROJ_LOAN_PROCEEDS'
  | 'RECALIBRATE_UNIFORM_RATIOS'
  | 'PRUNE_EXCESSIVE_DIVIDEND_DRAIN'
  | 'NORMALIZE_ZERO_COGS_OR_WC'
  | 'SETTLE_FINAL_YEAR_LT_BORROWINGS';

export interface CharteredAuditFinding {
  id: string;
  year?: number;
  severity: AuditFindingSeverity;
  category: AuditFindingCategory;
  standardRef: string; // e.g. "IAS 1 / IAS 7", "BRPD Loan Rescheduling Norm"
  title: string;
  description: string;
  impactSummary: string;
  currentValue?: string;
  expectedValue?: string;
  isAutoRectifiable: boolean;
  requiresManualVerification: boolean;
  manualGuidance?: string;
  rectificationAction?: AuditRectificationActionId;
  rectificationPreview?: string;
}

export interface CharteredAuditPassedCheck {
  id: string;
  category: AuditFindingCategory;
  standardRef: string;
  label: string;
  detail: string;
}

export interface CharteredAuditReport {
  auditedAt: string;
  auditedYearsCount: number;
  overallOpinion: 'UNQUALIFIED_CLEAN' | 'QUALIFIED_ACTION_REQUIRED' | 'ADVERSE_MATHEMATICAL_ERROR';
  autoRectifiableCount: number;
  manualVerificationCount: number;
  criticalCount: number;
  warningCount: number;
  findings: CharteredAuditFinding[];
  passedChecks: CharteredAuditPassedCheck[];
}

export interface InstantRectificationSnapshot {
  capturedAt: string;
  appliedFindingIds: string[];
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  cellOverrides: StatementCellOverrides;
}

// ---------------- AI-BASED LOAN ADJUSTMENT TYPES ---------------- //
export interface AILoanAdjustmentYearPlan {
  year: number;
  isProjected: boolean;
  periodStartISO: string;
  periodEndISO: string;
  activeDays: number;
  fyTotalDays: number;
  applicableInterestRatePct: number;
  openingLongTermLoan: number;
  disbursementAdjustment: number;
  periodInterestAccrued: number;
  capitalizedInterestAdjustment: number;
  scheduledPrincipalRepayment: number;
  closingLongTermLoan: number;
  financeCostAdjustment: number;
  reasoning: string;
}

export interface AILoanAdjustmentResult {
  generatedAt: string;
  modelUsed: string;
  methodologySummary: string;
  disbursementDateISO: string;
  reportingYearEnd: string;
  investmentAmount: number;
  applicableInterestRatePct: number;
  isFinalProjectedYearNil: boolean;
  years: AILoanAdjustmentYearPlan[];
  appliedAt?: string;
  fallbackUsed?: boolean;
  attemptsCount?: number;
  deterministicVerified?: boolean;
  validationWarnings?: string[];
}

// ---------------- EXCEL FINANCIAL STATEMENTS UPLOAD & IMPORT TYPES ---------------- //
export interface ExcelWorkbookSheetPayload {
  sheetName: string;
  rowCount: number;
  colCount: number;
  rows: (string | number | null)[][];
}

export interface UploadedExcelExtractedCustomItem {
  id: string;
  statement: 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets';
  section: string;
  label: string;
  sign: 'positive' | 'negative';
  valuesByYear: Record<number, number>;
}

export interface UploadedExcelExtractedYear {
  year: number;
  classification: 'previous' | 'projected';
  columnHeaderRaw?: string;
  income: Partial<Record<
    | 'revenue'
    | 'costOfSales'
    | 'grossProfit'
    | 'operatingExpenses'
    | 'depreciationExpense'
    | 'operatingProfit'
    | 'interestIncome'
    | 'financeCost'
    | 'profitBeforeTax'
    | 'taxExpense'
    | 'netProfit',
    number
  >>;
  previousOpexBreakdown?: Partial<Record<
    | 'salaryAndAllowances'
    | 'telephoneAndMobileBill'
    | 'postageAndCourier'
    | 'electricCharges'
    | 'entertainment'
    | 'printingAndStationery'
    | 'generalExpenses'
    | 'licenceAndRenewals'
    | 'auditAndProfessionalFee'
    | 'travellingAndConveyance'
    | 'newspaperAndPeriodicals'
    | 'sellingExp',
    number
  >>;
  balanceSheet: Partial<Record<
    | 'cashAndEquivalents'
    | 'tradeReceivables'
    | 'otherReceivables'
    | 'closingInventory'
    | 'otherCurrentAssets'
    | 'totalCurrentAssets'
    | 'propertyPlantEquipment'
    | 'intangibleAssets'
    | 'otherNonCurrentAssets'
    | 'totalNonCurrentAssets'
    | 'totalAssets'
    | 'tradePayables'
    | 'otherPayables'
    | 'shortTermBorrowings'
    | 'currentTaxPayable'
    | 'totalCurrentLiabilities'
    | 'longTermBorrowings'
    | 'totalNonCurrentLiabilities'
    | 'totalLiabilities'
    | 'shareCapital'
    | 'retainedEarnings'
    | 'reserves'
    | 'totalEquity'
    | 'totalLiabilitiesAndEquity',
    number
  >>;
  cashFlow: Partial<Record<
    | 'profitBeforeTax'
    | 'adjDepreciation'
    | 'adjAmortization'
    | 'adjFinanceCost'
    | 'adjInterestIncome'
    | 'adjLossGainDisposal'
    | 'operatingProfitBeforeWC'
    | 'changeInInventory'
    | 'changeInReceivables'
    | 'changeInOtherReceivables'
    | 'changeInOtherCA'
    | 'changeInPayables'
    | 'changeInOtherPayables'
    | 'cashGeneratedFromOperations'
    | 'incomeTaxPaid'
    | 'financeCostPaid'
    | 'netCashFromOperating'
    | 'purchasePPE'
    | 'salePPE'
    | 'purchaseIntangibles'
    | 'interestReceived'
    | 'dividendsReceived'
    | 'netCashFromInvesting'
    | 'financingProceedsShares'
    | 'financingProceedsBorrowings'
    | 'repaymentOfBorrowings'
    | 'financingRepaymentBorrowings'
    | 'financingDividendsPaid'
    | 'directlyEnteredFinancingCashFlow'
    | 'netCashFromFinancing'
    | 'netChangeInCash'
    | 'openingCash'
    | 'closingCashCalculated'
    | 'balanceSheetCash',
    number
  >>;
  equity: Partial<Record<
    | 'openingShareCapital'
    | 'shareCapitalIssued'
    | 'closingShareCapital'
    | 'openingRetainedEarnings'
    | 'netProfitForYear'
    | 'dividendsPaid'
    | 'closingRetainedEarnings'
    | 'openingReserves'
    | 'otherComprehensiveIncome'
    | 'closingReserves'
    | 'totalOpeningEquity'
    | 'totalClosingEquity',
    number
  >>;
  fixedAssets: Partial<Record<
    | 'costOpening'
    | 'additions'
    | 'disposals'
    | 'costClosing'
    | 'depOpening'
    | 'depCharge'
    | 'depDisposals'
    | 'depClosing'
    | 'netBookValue'
    | 'depRate',
    number
  >>;
}

export interface UploadedExcelParsedWorkbook {
  sourceFileName: string;
  uploadedAt: string;
  modelUsed?: string;
  fallbackUsed?: boolean;
  sheetNames: string[];
  detectedMetadata: {
    companyName?: string;
    registeredAddress?: string;
    reportingCurrency?: CurrencySymbol;
    reportingUnit?: MultiplierUnit;
    financialYearEnd?: FinancialYearEndOption;
    auditorName?: string;
    notes?: string;
  };
  years: UploadedExcelExtractedYear[];
  customItems: UploadedExcelExtractedCustomItem[];
  warnings: string[];
}

export interface ExcelUploadSnapshot {
  capturedAt: string;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  cellOverrides: StatementCellOverrides;
  labelOverrides: StatementLabelOverrides;
  statementConfig: StatementConfigItem[];
  companyProfile: CompanyProfile;
  inputMode: InputMode;
  noteEdits?: Record<number, { title?: string; textDescription?: string }>;
}

export interface AIUploadedReportGenerationResult {
  generatedAt: string;
  modelUsed: string;
  fallbackUsed: boolean;
  executiveSummary: string;
  recommendedFormatMode: StatementFormatMode;
  reconciliationFindings: string[];
  noteNarratives: {
    note1CorporateInfo?: string;
    note2BasisOfPreparation?: string;
  };
  customItemSectionOverrides?: Array<{
    id: string;
    statement: 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets';
    section: string;
  }>;
}

// ---------------- AI AUTOMATIC RECONCILIATION & USER INPUT PROTECTION TYPES ---------------- //

export type ProtectedInputSource =
  | 'driver_entry'
  | 'statement_cell'
  | 'fixed_asset_cell'
  | 'autofill_anchor'
  | 'excel_upload'
  | 'repayment_schedule'
  | 'custom_item'
  | 'visibility_omission';

export interface ProtectedUserInputEntry {
  key: string;
  year?: number;
  statement: 'driver' | 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets' | 'config';
  field: string;
  label: string;
  value: number | boolean;
  source: ProtectedInputSource;
  enteredAt: string;
  isProtected: boolean;
}

export interface ReconciliationChangeEvent {
  id: string;
  timestamp: string;
  action: 'edit' | 'omit' | 'restore' | 'add' | 'auto_fill' | 'config_change';
  statement: string;
  field: string;
  label: string;
  year?: number;
  previousValue?: number | boolean;
  newValue: number | boolean;
  autoCascadedCount: number;
  autoCascadedSummary: string[];
}

export type DetectedDiscrepancyCategory =
  | 'BALANCE_SHEET_IMBALANCE'
  | 'CASH_FLOW_VARIANCE'
  | 'EQUITY_CONTINUITY'
  | 'FIXED_ASSETS_SYNC'
  | 'INCOME_ARITHMETIC'
  | 'INTER_PERIOD_CONSISTENCY'
  | 'PAIRED_OMISSION_OR_CONFLICT'
  | 'LOAN_AMORTIZATION';

export interface DetectedModelDiscrepancy {
  id: string;
  year: number;
  severity: 'critical' | 'warning';
  category: DetectedDiscrepancyCategory;
  title: string;
  description: string;
  originatingItem: string;
  affectedStatements: string[];
  currentValue: number;
  expectedValue: number;
  variance: number;
  requiresProtectedInputPermission: boolean;
  conflictingProtectedKeys: string[];
  recommendedGuidance: string;
}

export type AIReconciliationTargetType =
  | 'year_driver'
  | 'statement_cell'
  | 'fixed_asset_cell'
  | 'custom_item'
  | 'clear_cell_override';

export interface AIReconciliationAdjustmentProposal {
  id: string;
  year: number;
  targetType: AIReconciliationTargetType;
  statement: 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets' | 'driver';
  field: string;
  itemLabel: string;
  targetKey: string;
  originalValue: number;
  proposedValue: number;
  adjustmentAmount: number;
  reason: string;
  affectedItems: string[];
  calculationExplanation: string;
  overallImpact: string;
  modifiesProtectedUserInput: boolean;
  permissionRequiredReason?: string;
  status: 'pending' | 'approved' | 'rejected' | 'modified';
  userModifiedValue?: number;
}

export interface AIReconciliationUnresolvedIssue {
  id: string;
  year?: number;
  title: string;
  cause: string;
  blockedByProtectedInputs: string[];
  recommendedAction: string;
}

export interface AIReconciliationSessionResult {
  analyzedAt: string;
  modelUsed: string;
  fallbackUsed: boolean;
  summary: string;
  discrepancyCountBefore: number;
  proposals: AIReconciliationAdjustmentProposal[];
  unresolvedIssues: AIReconciliationUnresolvedIssue[];
  requiresUserApproval: boolean;
}

export interface AIReconciliationUndoSnapshot {
  capturedAt: string;
  description: string;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  cellOverrides: StatementCellOverrides;
  statementConfig: StatementConfigItem[];
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
}

// ---------------- PROJECTED LONG-TERM LOAN GRADUAL AMORTIZATION & SETTLEMENT TYPES ---------------- //

export interface ProjectedLoanYearPlan {
  year: number;
  openingLongTermLoan: number;
  authorizedAdditionalBorrowings: number;
  scheduledOrPlannedLtRepayment: number;
  closingLongTermLoan: number;
  shortTermBorrowings: number;
  estimatedFinanceCost: number;
  projectedEbitda: number;
  preFinancingOperatingCashFlow: number;
  projectedCapex: number;
  projectedDividends: number;
  netCashAfterDebtService: number;
  projectedClosingCash: number;
  ebitdaDscr: number;
  cashDscr: number;
  repaymentCapacitySharePct: number;
  capacityStatus: 'STRONG' | 'ADEQUATE' | 'TIGHT' | 'DEFICIT';
  isScheduleLocked: boolean;
  isUserProtected: boolean;
  rationale?: string;
}

export interface LoanRepaymentCapacityAssessment {
  openingLongTermLoan: number;
  totalAuthorizedAdditions: number;
  totalPrincipalToSettle: number;
  finalProjectedYear: number;
  finalClosingLongTermLoan: number;
  isFinalYearNil: boolean;
  isGraduallyDecreasing: boolean;
  projectedYearsCount: number;
  cumulativePreFinanceOcf: number;
  cumulativeCapexAndDividends: number;
  cumulativeEstimatedInterest: number;
  cumulativeNetCapacityForPrincipal: number;
  capacitySurplusOrShortfall: number;
  hasCapacityShortfall: boolean;
  shortfallYears: number[];
  minEbitdaDscr: number;
  minCashDscr: number;
  minProjectedClosingCash: number;
  recommendedMinHorizonYears: number;
  warnings: string[];
  userActionGuidance: string[];
}

export interface ProjectedLongTermLoanPlan {
  generatedAt: string;
  mode: 'capacity_weighted' | 'ai_recommended' | 'schedule_locked';
  modelUsed?: string;
  fallbackUsed?: boolean;
  methodologySummary: string;
  capacityAssessment: LoanRepaymentCapacityAssessment;
  years: ProjectedLoanYearPlan[];
}
