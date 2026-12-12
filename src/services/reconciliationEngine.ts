import {
  AIReconciliationAdjustmentProposal,
  AIReconciliationSessionResult,
  AIReconciliationUnresolvedIssue,
  BalanceSheetYear,
  CashFlowStatementYear,
  CompanyProfile,
  DetectedModelDiscrepancy,
  EquityStatementYear,
  IncomeStatementYear,
  ProjectionAssumptions,
  ProtectedInputSource,
  ProtectedUserInputEntry,
  ReconciliationChangeEvent,
  ScheduleOfFixedAssetsYear,
  StatementCellOverrides,
  StatementConfigItem,
  YearDataInput,
} from '../types/financial';
import {
  calculateBalanceSheet,
  calculateCashFlowStatement,
  calculateEquityStatement,
  calculateIncomeStatement,
  calculateScheduleOfFixedAssets,
  FIXED_ASSET_CATEGORY_CONFIG_IDS,
  getVisibleCustomItemsSum,
  getVisibleUnscopedCustomItemsSum,
  recalculateYearOnLoanOrRateChange,
  STD_BS_SECTIONS,
} from './financialEngine';

const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;

// ---------------- CANONICAL KEY HELPERS FOR PROTECTED INPUT REGISTRY ---------------- //

export function buildProtectedDriverKey(year: number, field: string): string {
  return `driver:${year}:${field}`;
}

export function buildProtectedCellKey(statement: string, field: string, year: number): string {
  return `cell:${statement}_${field}:${year}`;
}

export function buildProtectedFAKey(year: number, catIndex: number, field: string): string {
  return `fa:${year}:${catIndex}_${field}`;
}

export function buildProtectedCustomKey(itemId: string, year: number): string {
  return `custom:${itemId}:${year}`;
}

export function buildProtectedConfigKey(configId: string): string {
  return `vis:${configId}`;
}

const DRIVER_TO_CELL_ALIASES: Record<string, Array<{ statement: string; field: string }>> = {
  salesRevenue: [{ statement: 'income', field: 'revenue' }],
  costOfSales: [{ statement: 'income', field: 'costOfSales' }],
  operatingExpenses: [{ statement: 'income', field: 'operatingExpenses' }],
  financeCost: [
    { statement: 'income', field: 'financeCost' },
    { statement: 'cf', field: 'adjFinanceCost' },
    { statement: 'cf', field: 'financeCostPaid' },
  ],
  netProfit: [
    { statement: 'income', field: 'netProfit' },
    { statement: 'eq', field: 'netProfitForYear' },
  ],
  closingInventory: [{ statement: 'bs', field: 'closingInventory' }],
  tradeReceivables: [{ statement: 'bs', field: 'tradeReceivables' }],
  otherReceivables: [{ statement: 'bs', field: 'otherReceivables' }],
  otherCurrentAssets: [{ statement: 'bs', field: 'otherCurrentAssets' }],
  intangibleAssets: [{ statement: 'bs', field: 'intangibleAssets' }],
  tradePayables: [{ statement: 'bs', field: 'tradePayables' }],
  otherPayables: [{ statement: 'bs', field: 'otherPayables' }],
  shortTermBorrowings: [{ statement: 'bs', field: 'shortTermBorrowings' }],
  longTermBorrowings: [{ statement: 'bs', field: 'longTermBorrowings' }],
  shareCapital: [{ statement: 'bs', field: 'shareCapital' }],
  dividendsPaid: [
    { statement: 'eq', field: 'dividendsPaid' },
    { statement: 'cf', field: 'financingDividendsPaid' },
  ],
  repaymentOfBorrowings: [
    { statement: 'cf', field: 'repaymentOfBorrowings' },
    { statement: 'cf', field: 'financingRepaymentBorrowings' },
  ],
  financingProceedsBorrowings: [{ statement: 'cf', field: 'financingProceedsBorrowings' }],
  financingProceedsShares: [
    { statement: 'cf', field: 'financingProceedsShares' },
    { statement: 'eq', field: 'shareCapitalIssued' },
  ],
  cashFlowFromFinancing: [{ statement: 'cf', field: 'directlyEnteredFinancingCashFlow' }],
  cashAndEquivalentsBS: [
    { statement: 'bs', field: 'cashAndEquivalents' },
    { statement: 'cf', field: 'balanceSheetCash' },
  ],
};

export function findMatchingProtectedKeys(
  targetKey: string,
  protectedInputs: Record<string, ProtectedUserInputEntry>,
  yearObj?: YearDataInput | null
): string[] {
  const matches = new Set<string>();
  const direct = protectedInputs[targetKey];
  if (direct?.isProtected) {
    matches.add(targetKey);
  }

  // Cross-check aliases between driver:* and cell:*
  if (targetKey.startsWith('driver:')) {
    const [, yrStr, field] = targetKey.split(':');
    const yr = Number(yrStr);
    for (const alias of DRIVER_TO_CELL_ALIASES[field] || []) {
      const ck = buildProtectedCellKey(alias.statement, alias.field, yr);
      if (protectedInputs[ck]?.isProtected) matches.add(ck);
    }
    if (
      yearObj?.isScheduleLocked &&
      (field === 'financeCost' || field === 'repaymentOfBorrowings' || field === 'longTermBorrowings')
    ) {
      matches.add(`schedule_lock:${yr}:${field}`);
    }
  } else if (targetKey.startsWith('cell:')) {
    const [, stmtField, yrStr] = targetKey.split(':');
    const yr = Number(yrStr);
    const underscoreIdx = stmtField.indexOf('_');
    const stmt = underscoreIdx > 0 ? stmtField.slice(0, underscoreIdx) : '';
    const field = underscoreIdx > 0 ? stmtField.slice(underscoreIdx + 1) : stmtField;
    for (const [drvField, aliases] of Object.entries(DRIVER_TO_CELL_ALIASES)) {
      if (aliases.some(a => a.statement === stmt && a.field === field)) {
        const dk = buildProtectedDriverKey(yr, drvField);
        if (protectedInputs[dk]?.isProtected) matches.add(dk);
        if (
          yearObj?.isScheduleLocked &&
          (drvField === 'financeCost' || drvField === 'repaymentOfBorrowings' || drvField === 'longTermBorrowings')
        ) {
          matches.add(`schedule_lock:${yr}:${drvField}`);
        }
      }
    }
  }

  return Array.from(matches);
}

export function isTargetKeyProtected(
  targetKey: string,
  protectedInputs: Record<string, ProtectedUserInputEntry>,
  yearObj?: YearDataInput | null
): boolean {
  return findMatchingProtectedKeys(targetKey, protectedInputs, yearObj).length > 0;
}

export function registerProtectedInput(
  prev: Record<string, ProtectedUserInputEntry>,
  entry: Omit<ProtectedUserInputEntry, 'enteredAt' | 'isProtected'>
): Record<string, ProtectedUserInputEntry> {
  return {
    ...prev,
    [entry.key]: {
      ...entry,
      enteredAt: new Date().toISOString(),
      isProtected: true,
    },
  };
}

export function toggleProtectedInputLock(
  prev: Record<string, ProtectedUserInputEntry>,
  key: string,
  isProtected: boolean
): Record<string, ProtectedUserInputEntry> {
  const existing = prev[key];
  if (!existing) return prev;
  return {
    ...prev,
    [key]: {
      ...existing,
      isProtected,
    },
  };
}

// ---------------- AUTOMATIC INTERCONNECTED CASCADE ENGINE ---------------- //

function cloneCellOverrides(ov: StatementCellOverrides): StatementCellOverrides {
  const next: StatementCellOverrides = {};
  for (const [k, yrMap] of Object.entries(ov)) {
    next[k] = { ...yrMap };
  }
  return next;
}

function setOverrideValue(
  ov: StatementCellOverrides,
  key: string,
  year: number,
  val: number
): void {
  if (!ov[key]) ov[key] = {};
  ov[key][year] = r2(val);
}

function deleteOverrideValue(ov: StatementCellOverrides, key: string, year: number): boolean {
  if (!ov[key] || ov[key][year] === undefined) return false;
  delete ov[key][year];
  if (Object.keys(ov[key]).length === 0) {
    delete ov[key];
  }
  return true;
}

export interface AutoCascadeParams {
  allYearsInputs: YearDataInput[];
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  assumptions: ProjectionAssumptions;
  cellOverrides: StatementCellOverrides;
  statementConfig: StatementConfigItem[];
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
  editedStatement: string;
  editedField: string;
  editedYear?: number;
}

export interface AutoCascadeResult {
  cellOverrides: StatementCellOverrides;
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  cascadedSummary: string[];
}

/**
 * Automatically updates changeable (non-protected) interconnected items whenever a user
 * edits, omits, adds, or restores a statement line item, driver, or Fixed Asset cell.
 * Strictly NEVER modifies any key marked protected in `protectedUserInputs`.
 */
export function applyAutomaticInterconnectedCascade(params: AutoCascadeParams): AutoCascadeResult {
  const {
    allYearsInputs,
    assumptions,
    statementConfig,
    protectedUserInputs,
    editedStatement,
    editedField,
    editedYear,
  } = params;

  const nextOverrides = cloneCellOverrides(params.cellOverrides);
  const nextHistStore = { ...params.historicalYearsStore };
  const nextProjOverrides = { ...params.customProjectedOverrides };
  const cascadedSummary: string[] = [];

  const configVis = new Map<string, boolean>(statementConfig.map(c => [c.id, c.isVisible]));
  const isVis = (id: string) => configVis.get(id) ?? true;
  const yearMap = new Map<number, YearDataInput>(allYearsInputs.map(y => [y.year, y]));
  const canEditKey = (key: string, yr: number) =>
    !isTargetKeyProtected(key, protectedUserInputs, yearMap.get(yr));

  const targetYears =
    editedYear !== undefined
      ? allYearsInputs.filter(y => y.year >= editedYear).map(y => y.year)
      : allYearsInputs.map(y => y.year);

  // 1. Handle statementConfig visibility toggles / custom item edits
  if (editedStatement === 'config' || editedStatement === 'custom') {
    for (const yr of allYearsInputs.map(y => y.year)) {
      if (!isVis('inc_depreciationExpense') && canEditKey(buildProtectedCellKey('cf', 'adjDepreciation', yr), yr)) {
        if (deleteOverrideValue(nextOverrides, 'cf_adjDepreciation', yr)) {
          cascadedSummary.push(`FY ${yr}: Synced CF Depreciation Add-Back with omitted P&L Depreciation`);
        }
      }
      if (!isVis('inc_financeCost')) {
        if (canEditKey(buildProtectedCellKey('cf', 'adjFinanceCost', yr), yr)) {
          deleteOverrideValue(nextOverrides, 'cf_adjFinanceCost', yr);
        }
        if (canEditKey(buildProtectedCellKey('cf', 'financeCostPaid', yr), yr)) {
          deleteOverrideValue(nextOverrides, 'cf_financeCostPaid', yr);
        }
      }
      if (!isVis('inc_interestIncome')) {
        if (canEditKey(buildProtectedCellKey('cf', 'adjInterestIncome', yr), yr)) {
          deleteOverrideValue(nextOverrides, 'cf_adjInterestIncome', yr);
        }
        if (canEditKey(buildProtectedCellKey('cf', 'interestReceived', yr), yr)) {
          deleteOverrideValue(nextOverrides, 'cf_interestReceived', yr);
        }
      }
      if (!isVis('inc_taxExpense') && canEditKey(buildProtectedCellKey('bs', 'currentTaxPayable', yr), yr)) {
        if (deleteOverrideValue(nextOverrides, 'bs_currentTaxPayable', yr)) {
          cascadedSummary.push(`FY ${yr}: Cleared stale Tax Payable override after Tax Expense omission`);
        }
      }
      if (!isVis('bs_closingInventory') && canEditKey(buildProtectedCellKey('cf', 'changeInInventory', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInInventory', yr);
      }
      if (!isVis('bs_tradeReceivables') && canEditKey(buildProtectedCellKey('cf', 'changeInReceivables', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInReceivables', yr);
      }
      if (!isVis('bs_otherReceivables') && canEditKey(buildProtectedCellKey('cf', 'changeInOtherReceivables', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInOtherReceivables', yr);
      }
      if (!isVis('bs_otherCurrentAssets') && canEditKey(buildProtectedCellKey('cf', 'changeInOtherCA', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInOtherCA', yr);
      }
      if (!isVis('bs_tradePayables') && canEditKey(buildProtectedCellKey('cf', 'changeInPayables', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInPayables', yr);
      }
      if (!isVis('bs_otherPayables') && canEditKey(buildProtectedCellKey('cf', 'changeInOtherPayables', yr), yr)) {
        deleteOverrideValue(nextOverrides, 'cf_changeInOtherPayables', yr);
      }
    }
  }

  // 2. When Income Statement line items are edited, release unprotected derived subtotals & cash/equity links
  if (editedStatement === 'income' && editedYear !== undefined) {
    const subtotalFields = ['grossProfit', 'operatingProfit', 'profitBeforeTax', 'netProfit'];
    for (const sf of subtotalFields) {
      if (sf !== editedField && canEditKey(buildProtectedCellKey('income', sf, editedYear), editedYear)) {
        if (deleteOverrideValue(nextOverrides, `income_${sf}`, editedYear)) {
          cascadedSummary.push(`FY ${editedYear}: Recalculated P&L ${sf}`);
        }
      }
    }
    if (canEditKey(buildProtectedCellKey('cf', 'profitBeforeTax', editedYear), editedYear)) {
      if (deleteOverrideValue(nextOverrides, 'cf_profitBeforeTax', editedYear)) {
        cascadedSummary.push(`FY ${editedYear}: Synced Cash Flow PBT`);
      }
    }
    if (canEditKey(buildProtectedCellKey('eq', 'netProfitForYear', editedYear), editedYear)) {
      if (deleteOverrideValue(nextOverrides, 'eq_netProfitForYear', editedYear)) {
        cascadedSummary.push(`FY ${editedYear}: Synced Equity Net Profit`);
      }
    }

    // If Depreciation Expense in P&L was directly edited, propagate to unprotected Fixed Assets category charges
    if (editedField === 'depreciationExpense') {
      const faBefore = calculateScheduleOfFixedAssets(allYearsInputs, {
        statementConfig,
        cellOverrides: nextOverrides,
      });
      const faYr = faBefore.find(f => f.year === editedYear);
      const targetDep = Math.max(0, nextOverrides.income_depreciationExpense?.[editedYear] ?? 0);
      if (faYr) {
        const anyFaProtected = FIXED_ASSET_CATEGORY_CONFIG_IDS.some((_, idx) =>
          isTargetKeyProtected(buildProtectedFAKey(editedYear, idx, 'depCharge'), protectedUserInputs)
        );
        if (!anyFaProtected && faYr.allCategories && faYr.allCategories.length > 0) {
          const baseTotalDep = faYr.allCategories.reduce((s, c) => s + c.depCharge, 0);
          let remaining = targetDep;
          faYr.allCategories.forEach((cat, idx) => {
            const share =
              idx === faYr.allCategories!.length - 1
                ? remaining
                : baseTotalDep > 0
                ? Math.round((targetDep * cat.depCharge) / baseTotalDep)
                : Math.round(targetDep / faYr.allCategories!.length);
            const cleanShare = Math.max(0, r2(share));
            remaining = r2(remaining - cleanShare);
            setOverrideValue(nextOverrides, `fa_${idx}_depCharge`, editedYear, cleanShare);
            deleteOverrideValue(nextOverrides, `fa_${idx}_depClosing`, editedYear);
          });
          cascadedSummary.push(
            `FY ${editedYear}: Synchronized Fixed Assets Schedule depreciation charge to ${targetDep.toLocaleString()}`
          );
          if (canEditKey(buildProtectedCellKey('bs', 'propertyPlantEquipment', editedYear), editedYear)) {
            deleteOverrideValue(nextOverrides, 'bs_propertyPlantEquipment', editedYear);
          }
        }
      }
      if (canEditKey(buildProtectedCellKey('cf', 'adjDepreciation', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_adjDepreciation', editedYear);
        cascadedSummary.push(`FY ${editedYear}: Synced Cash Flow Depreciation Add-Back`);
      }
    }

    if (editedField === 'interestIncome') {
      if (canEditKey(buildProtectedCellKey('cf', 'adjInterestIncome', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_adjInterestIncome', editedYear);
      }
      if (canEditKey(buildProtectedCellKey('cf', 'interestReceived', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_interestReceived', editedYear);
      }
    }

    if (editedField === 'financeCost') {
      if (canEditKey(buildProtectedCellKey('cf', 'adjFinanceCost', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_adjFinanceCost', editedYear);
      }
      if (canEditKey(buildProtectedCellKey('cf', 'financeCostPaid', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_financeCostPaid', editedYear);
      }
    }

    if (editedField === 'taxExpense') {
      if (canEditKey(buildProtectedCellKey('bs', 'currentTaxPayable', editedYear), editedYear)) {
        if (deleteOverrideValue(nextOverrides, 'bs_currentTaxPayable', editedYear)) {
          cascadedSummary.push(`FY ${editedYear}: Synced Current Tax Payable with P&L Tax Expense`);
        }
      }
      if (canEditKey(buildProtectedCellKey('cf', 'incomeTaxPaid', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_incomeTaxPaid', editedYear);
      }
    }
  }

  // 3. When Fixed Assets categories are edited, sync unprotected CF CapEx / Disposals & BS PPE
  if (editedStatement === 'fixedAssets' && editedYear !== undefined) {
    if (
      editedField.endsWith('_additions') &&
      canEditKey(buildProtectedCellKey('cf', 'purchasePPE', editedYear), editedYear)
    ) {
      if (deleteOverrideValue(nextOverrides, 'cf_purchasePPE', editedYear)) {
        cascadedSummary.push(`FY ${editedYear}: Synced Cash Flow CapEx (Purchase of PPE) to Fixed Assets Schedule`);
      }
    }
    if (
      editedField.endsWith('_disposals') &&
      canEditKey(buildProtectedCellKey('cf', 'salePPE', editedYear), editedYear)
    ) {
      deleteOverrideValue(nextOverrides, 'cf_salePPE', editedYear);
    }
    if (
      editedField.endsWith('_depCharge') &&
      canEditKey(buildProtectedCellKey('income', 'depreciationExpense', editedYear), editedYear)
    ) {
      deleteOverrideValue(nextOverrides, 'income_depreciationExpense', editedYear);
      if (canEditKey(buildProtectedCellKey('cf', 'adjDepreciation', editedYear), editedYear)) {
        deleteOverrideValue(nextOverrides, 'cf_adjDepreciation', editedYear);
      }
      cascadedSummary.push(`FY ${editedYear}: Synced P&L & Cash Flow Depreciation to Fixed Assets Schedule`);
    }
    if (canEditKey(buildProtectedCellKey('bs', 'propertyPlantEquipment', editedYear), editedYear)) {
      if (deleteOverrideValue(nextOverrides, 'bs_propertyPlantEquipment', editedYear)) {
        cascadedSummary.push(`FY ${editedYear}: Synced Balance Sheet PPE (NBV) to Fixed Assets Schedule`);
      }
    }
  }

  // 4. Sync Working Capital deltas in Cash Flow if BS working capital was edited via Driver or Cell
  if ((editedStatement === 'bs' || editedStatement === 'driver') && editedYear !== undefined) {
    const wcPairs: Array<{ bsField: string; cfField: string; isAsset: boolean }> = [
      { bsField: 'closingInventory', cfField: 'changeInInventory', isAsset: true },
      { bsField: 'tradeReceivables', cfField: 'changeInReceivables', isAsset: true },
      { bsField: 'otherReceivables', cfField: 'changeInOtherReceivables', isAsset: true },
      { bsField: 'otherCurrentAssets', cfField: 'changeInOtherCA', isAsset: true },
      { bsField: 'tradePayables', cfField: 'changeInPayables', isAsset: false },
      { bsField: 'otherPayables', cfField: 'changeInOtherPayables', isAsset: false },
    ];

    for (const yr of targetYears) {
      const idx = allYearsInputs.findIndex(y => y.year === yr);
      if (idx <= 0) continue;
      const curr = allYearsInputs[idx];
      const prev = allYearsInputs[idx - 1];
      for (const pair of wcPairs) {
        if (editedField !== pair.bsField && yr !== editedYear) continue;
        const cfKey = buildProtectedCellKey('cf', pair.cfField, yr);
        if (!canEditKey(cfKey, yr)) continue;
        const currOverride = nextOverrides[`bs_${pair.bsField}`]?.[yr];
        const prevOverride = nextOverrides[`bs_${pair.bsField}`]?.[prev.year];
        if (currOverride !== undefined || prevOverride !== undefined) {
          const currVal = currOverride ?? ((curr as unknown as Record<string, number>)[pair.bsField] || 0);
          const prevVal = prevOverride ?? ((prev as unknown as Record<string, number>)[pair.bsField] || 0);
          const delta = pair.isAsset ? r2(-(currVal - prevVal)) : r2(currVal - prevVal);
          setOverrideValue(nextOverrides, `cf_${pair.cfField}`, yr, delta);
          cascadedSummary.push(`FY ${yr}: Updated Cash Flow ${pair.cfField} to ${delta.toLocaleString()}`);
        } else {
          deleteOverrideValue(nextOverrides, `cf_${pair.cfField}`, yr);
        }
      }
    }
  }

  // 5. Release unprotected BS Cash & Equity ties across affected years when upstream P&L/CF/Equity moves
  for (const yr of targetYears) {
    if (
      editedStatement !== 'bs' &&
      canEditKey(buildProtectedCellKey('bs', 'cashAndEquivalents', yr), yr) &&
      deleteOverrideValue(nextOverrides, 'bs_cashAndEquivalents', yr)
    ) {
      cascadedSummary.push(`FY ${yr}: Synced Balance Sheet Cash to Cash Flow closing cash`);
    }
    if (
      editedStatement !== 'bs' &&
      canEditKey(buildProtectedCellKey('cf', 'balanceSheetCash', yr), yr)
    ) {
      deleteOverrideValue(nextOverrides, 'cf_balanceSheetCash', yr);
    }
    if (editedStatement === 'income' || editedStatement === 'equity' || editedStatement === 'driver') {
      if (
        editedField !== 'retainedEarnings' &&
        canEditKey(buildProtectedCellKey('bs', 'retainedEarnings', yr), yr) &&
        deleteOverrideValue(nextOverrides, 'bs_retainedEarnings', yr)
      ) {
        cascadedSummary.push(`FY ${yr}: Synced BS Retained Earnings to Statement of Equity`);
      }
      if (
        editedField !== 'reserves' &&
        canEditKey(buildProtectedCellKey('bs', 'reserves', yr), yr)
      ) {
        deleteOverrideValue(nextOverrides, 'bs_reserves', yr);
      }
    }
    if (
      (editedStatement === 'bs' || editedStatement === 'equity') &&
      editedField === 'shareCapital' &&
      canEditKey(buildProtectedCellKey('eq', 'closingShareCapital', yr), yr)
    ) {
      deleteOverrideValue(nextOverrides, 'eq_closingShareCapital', yr);
    }

    // Recompute subtotal overrides if user didn't protect them
    if (editedStatement === 'cf') {
      for (const cfSub of [
        'operatingProfitBeforeWC',
        'cashGeneratedFromOperations',
        'netCashFromOperating',
        'netCashFromInvesting',
        'netCashFromFinancing',
        'netChangeInCash',
        'closingCashCalculated',
      ]) {
        if (cfSub !== editedField && canEditKey(buildProtectedCellKey('cf', cfSub, yr), yr)) {
          deleteOverrideValue(nextOverrides, `cf_${cfSub}`, yr);
        }
      }
    }
    if (editedStatement === 'bs') {
      for (const bsSub of [
        'totalCurrentAssets',
        'totalNonCurrentAssets',
        'totalAssets',
        'totalCurrentLiabilities',
        'totalNonCurrentLiabilities',
        'totalLiabilities',
        'totalEquity',
        'totalLiabilitiesAndEquity',
      ]) {
        if (bsSub !== editedField && canEditKey(buildProtectedCellKey('bs', bsSub, yr), yr)) {
          deleteOverrideValue(nextOverrides, `bs_${bsSub}`, yr);
        }
      }
    }
  }

  // Silence unused lint if assumptions wasn't mutated directly in this pass
  void assumptions;
  void recalculateYearOnLoanOrRateChange;

  return {
    cellOverrides: nextOverrides,
    historicalYearsStore: nextHistStore,
    customProjectedOverrides: nextProjOverrides,
    cascadedSummary: Array.from(new Set(cascadedSummary)).slice(0, 12),
  };
}

// ---------------- COMPREHENSIVE DISCREPANCY DETECTION & TRACING ---------------- //

export interface DiscrepancyDetectionInput {
  allYearsInputs: YearDataInput[];
  incomeStatements: IncomeStatementYear[];
  balanceSheets: BalanceSheetYear[];
  cashFlowStatements: CashFlowStatementYear[];
  equityStatements: EquityStatementYear[];
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[];
  statementConfig: StatementConfigItem[];
  cellOverrides: StatementCellOverrides;
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
}

export function detectAllModelDiscrepancies(
  input: DiscrepancyDetectionInput
): DetectedModelDiscrepancy[] {
  const {
    allYearsInputs,
    incomeStatements,
    balanceSheets,
    cashFlowStatements,
    equityStatements,
    fixedAssetsSchedule,
    statementConfig,
    cellOverrides,
    protectedUserInputs,
  } = input;

  const discrepancies: DetectedModelDiscrepancy[] = [];
  const configMap = new Map(statementConfig.map(c => [c.id, c.isVisible]));
  const vis = (id: string) => configMap.get(id) ?? true;

  const collectProtectedKeysForYear = (yr: number, prefixes: string[]): string[] => {
    const out: string[] = [];
    const yrObj = allYearsInputs.find(y => y.year === yr);
    for (const [key, entry] of Object.entries(protectedUserInputs)) {
      if (!entry.isProtected) continue;
      if (entry.year !== yr && entry.year !== undefined) continue;
      if (prefixes.some(p => key.startsWith(p))) {
        out.push(key);
      }
    }
    if (yrObj?.isScheduleLocked && prefixes.some(p => p.includes('cf_') || p.includes('income_financeCost') || p.includes('driver:'))) {
      out.push(`schedule_lock:${yr}`);
    }
    return Array.from(new Set(out));
  };

  allYearsInputs.forEach((yrInput, idx) => {
    const yr = yrInput.year;
    const inc = incomeStatements[idx];
    const bs = balanceSheets[idx];
    const cf = cashFlowStatements[idx];
    const eq = equityStatements[idx];
    const fa = fixedAssetsSchedule[idx];
    if (!inc || !bs || !cf || !eq || !fa) return;

    // 1. Balance Sheet Equilibrium (Assets vs Liabilities + Equity)
    if (Math.abs(bs.balanceCheck) > 0.01) {
      const hiddenBsIds = statementConfig
        .filter(c => c.statement === 'balanceSheet' && !c.isVisible)
        .map(c => c.label);
      const bsOverrideFields = Object.entries(cellOverrides)
        .filter(([k, map]) => k.startsWith('bs_') && map[yr] !== undefined)
        .map(([k]) => k.replace('bs_', ''));
      const customBsItems = statementConfig
        .filter(c => c.isCustom && c.isVisible && (c.statement === 'balanceSheet' || c.statement === 'equity'))
        .map(c => c.label);

      const originatingParts: string[] = [];
      if (bsOverrideFields.length > 0) originatingParts.push(`BS edits (${bsOverrideFields.join(', ')})`);
      if (hiddenBsIds.length > 0) originatingParts.push(`Omitted BS lines (${hiddenBsIds.join(', ')})`);
      if (customBsItems.length > 0) originatingParts.push(`Custom BS/Equity lines (${customBsItems.join(', ')})`);
      const originatingItem =
        originatingParts.length > 0
          ? originatingParts.join(' · ')
          : 'Statement of Financial Position';

      const protectedKeys = collectProtectedKeysForYear(yr, [
        `cell:bs_`,
        `driver:${yr}:`,
        `custom:`,
        `vis:bs_`,
      ]);

      discrepancies.push({
        id: `bs_imbalance_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'BALANCE_SHEET_IMBALANCE',
        title: `FY ${yr}: Balance Sheet Out of Balance (${bs.balanceCheck > 0 ? '+' : ''}${bs.balanceCheck.toLocaleString()})`,
        description: `Total Assets (${bs.totalAssets.toLocaleString()}) does not equal Total Liabilities & Equity (${bs.totalLiabilitiesAndEquity.toLocaleString()}).`,
        originatingItem,
        affectedStatements: ['Balance Sheet', 'Cash Flow', 'Equity'],
        currentValue: bs.totalAssets,
        expectedValue: bs.totalLiabilitiesAndEquity,
        variance: bs.balanceCheck,
        requiresProtectedInputPermission: protectedKeys.length > 0,
        conflictingProtectedKeys: protectedKeys,
        recommendedGuidance:
          'Run AI Automatic Reconciliation to adjust changeable non-protected asset/liability items realistically while preserving all user-entered figures.',
      });
    }

    // 2. Cash Flow vs Balance Sheet Cash
    if (Math.abs(cf.reconciliationDifference) > 0.01) {
      const protectedKeys = collectProtectedKeysForYear(yr, [
        `cell:bs_cashAndEquivalents:${yr}`,
        `cell:cf_`,
        `driver:${yr}:cashAndEquivalentsBS`,
      ]);
      const bsCashOv = cellOverrides.bs_cashAndEquivalents?.[yr] !== undefined;
      discrepancies.push({
        id: `cf_variance_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'CASH_FLOW_VARIANCE',
        title: `FY ${yr}: Cash Flow Reconciliation Variance (${cf.reconciliationDifference > 0 ? '+' : ''}${cf.reconciliationDifference.toLocaleString()})`,
        description: `Calculated Closing Cash (${cf.closingCashCalculated.toLocaleString()}) differs from Stated Balance Sheet Cash (${cf.balanceSheetCash.toLocaleString()}).`,
        originatingItem: bsCashOv ? 'Balance Sheet Cash override' : 'Cash Flow / Working Capital / Financing movement',
        affectedStatements: ['Cash Flow Statement', 'Balance Sheet'],
        currentValue: cf.closingCashCalculated,
        expectedValue: cf.balanceSheetCash,
        variance: cf.reconciliationDifference,
        requiresProtectedInputPermission: protectedKeys.length > 0,
        conflictingProtectedKeys: protectedKeys,
        recommendedGuidance:
          'Adjust changeable working capital, CapEx, or non-protected cash items so derived closing cash reconciles identically with Balance Sheet cash.',
      });
    }

    // 3. Equity Statement vs Balance Sheet Equity & Inter-Period RE Continuity
    const customBsEq = r2(
      getVisibleCustomItemsSum(statementConfig, 'balanceSheet', yr, 'Equity') +
        getVisibleUnscopedCustomItemsSum(statementConfig, 'balanceSheet', yr, STD_BS_SECTIONS)
    );
    const expectedBsTotalEq = r2(eq.totalClosingEquity + customBsEq);
    const eqGap = r2(bs.totalEquity - expectedBsTotalEq);
    if (Math.abs(eqGap) > 0.01) {
      const protectedKeys = collectProtectedKeysForYear(yr, [
        `cell:bs_shareCapital:${yr}`,
        `cell:bs_retainedEarnings:${yr}`,
        `cell:bs_reserves:${yr}`,
        `cell:eq_`,
      ]);
      discrepancies.push({
        id: `eq_bs_mismatch_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'EQUITY_CONTINUITY',
        title: `FY ${yr}: Equity Statement vs Balance Sheet Equity Variance (${eqGap > 0 ? '+' : ''}${eqGap.toLocaleString()})`,
        description: `Balance Sheet Total Equity (${bs.totalEquity.toLocaleString()}) differs from Statement of Changes in Equity closing balance (${expectedBsTotalEq.toLocaleString()}).`,
        originatingItem: 'Share Capital / Retained Earnings / Reserves',
        affectedStatements: ['Statement of Changes in Equity', 'Balance Sheet'],
        currentValue: bs.totalEquity,
        expectedValue: expectedBsTotalEq,
        variance: eqGap,
        requiresProtectedInputPermission: protectedKeys.length > 0,
        conflictingProtectedKeys: protectedKeys,
        recommendedGuidance: 'Align changeable Equity movement lines with Balance Sheet Equity balances.',
      });
    }

    if (Math.abs(eq.netProfitForYear - inc.netProfit) > 0.01 && vis('eq_netProfitForYear')) {
      discrepancies.push({
        id: `eq_npat_mismatch_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'EQUITY_CONTINUITY',
        title: `FY ${yr}: Equity Net Profit (${eq.netProfitForYear.toLocaleString()}) != Income Statement NPAT (${inc.netProfit.toLocaleString()})`,
        description: 'Net profit transferred to Statement of Changes in Equity does not match Income Statement Net Profit After Tax.',
        originatingItem: 'Equity Net Profit / P&L Net Profit',
        affectedStatements: ['Income Statement', 'Statement of Changes in Equity', 'Balance Sheet'],
        currentValue: eq.netProfitForYear,
        expectedValue: inc.netProfit,
        variance: r2(eq.netProfitForYear - inc.netProfit),
        requiresProtectedInputPermission: isTargetKeyProtected(
          buildProtectedCellKey('eq', 'netProfitForYear', yr),
          protectedUserInputs,
          yrInput
        ),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:eq_netProfitForYear:${yr}`, `cell:income_netProfit:${yr}`]),
        recommendedGuidance: 'Synchronize Equity Net Profit for the year with Income Statement Net Profit.',
      });
    }

    if (idx > 0) {
      const prevEq = equityStatements[idx - 1];
      if (Math.abs(eq.openingRetainedEarnings - prevEq.closingRetainedEarnings) > 0.01 && vis('eq_openingRetainedEarnings')) {
        discrepancies.push({
          id: `eq_re_roll_${yr}`,
          year: yr,
          severity: 'warning',
          category: 'EQUITY_CONTINUITY',
          title: `FY ${yr}: Opening Retained Earnings Continuity Gap`,
          description: `Opening Retained Earnings (${eq.openingRetainedEarnings.toLocaleString()}) differs from FY ${prevEq.year} Closing Retained Earnings (${prevEq.closingRetainedEarnings.toLocaleString()}).`,
          originatingItem: 'Opening Retained Earnings',
          affectedStatements: ['Statement of Changes in Equity', 'Balance Sheet'],
          currentValue: eq.openingRetainedEarnings,
          expectedValue: prevEq.closingRetainedEarnings,
          variance: r2(eq.openingRetainedEarnings - prevEq.closingRetainedEarnings),
          requiresProtectedInputPermission: isTargetKeyProtected(
            buildProtectedCellKey('eq', 'openingRetainedEarnings', yr),
            protectedUserInputs,
            yrInput
          ),
          conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:eq_openingRetainedEarnings:${yr}`]),
          recommendedGuidance: 'Link opening retained earnings continuously to prior year closing retained earnings.',
        });
      }
    }

    // 4. Fixed Assets Schedule Sync (FA vs P&L Dep, BS PPE, CF CapEx)
    if (vis('inc_depreciationExpense') && Math.abs(fa.totalDepCharge - inc.depreciationExpense) > 0.01) {
      discrepancies.push({
        id: `fa_dep_sync_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'FIXED_ASSETS_SYNC',
        title: `FY ${yr}: Fixed Assets Depreciation (${fa.totalDepCharge.toLocaleString()}) != P&L Depreciation (${inc.depreciationExpense.toLocaleString()})`,
        description: 'Depreciation charge in the Schedule of Fixed Assets does not match Income Statement depreciation expense.',
        originatingItem: 'Depreciation Expense / Fixed Assets Schedule',
        affectedStatements: ['Fixed Assets Schedule', 'Income Statement', 'Balance Sheet', 'Cash Flow'],
        currentValue: inc.depreciationExpense,
        expectedValue: fa.totalDepCharge,
        variance: r2(inc.depreciationExpense - fa.totalDepCharge),
        requiresProtectedInputPermission:
          isTargetKeyProtected(buildProtectedCellKey('income', 'depreciationExpense', yr), protectedUserInputs, yrInput),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:income_depreciationExpense:${yr}`, `fa:${yr}:`]),
        recommendedGuidance: 'Align P&L Depreciation Expense and Schedule of Fixed Assets depreciation charge.',
      });
    }

    if (vis('bs_propertyPlantEquipment') && Math.abs(fa.totalNetBookValue - bs.propertyPlantEquipment) > 0.01) {
      discrepancies.push({
        id: `fa_ppe_sync_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'FIXED_ASSETS_SYNC',
        title: `FY ${yr}: Balance Sheet PPE (${bs.propertyPlantEquipment.toLocaleString()}) != Fixed Assets NBV (${fa.totalNetBookValue.toLocaleString()})`,
        description: 'Carrying value of Property, Plant & Equipment on the Balance Sheet differs from Net Book Value in the Fixed Assets Schedule.',
        originatingItem: 'Property, Plant & Equipment (NBV)',
        affectedStatements: ['Balance Sheet', 'Fixed Assets Schedule'],
        currentValue: bs.propertyPlantEquipment,
        expectedValue: fa.totalNetBookValue,
        variance: r2(bs.propertyPlantEquipment - fa.totalNetBookValue),
        requiresProtectedInputPermission:
          isTargetKeyProtected(buildProtectedCellKey('bs', 'propertyPlantEquipment', yr), protectedUserInputs, yrInput),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:bs_propertyPlantEquipment:${yr}`, `fa:${yr}:`]),
        recommendedGuidance: 'Synchronize BS PPE carrying amount with Fixed Assets Schedule Net Book Value.',
      });
    }

    if (vis('cf_pur_ppe') && Math.abs(cf.purchasePPE + fa.totalAdditions) > 0.01) {
      discrepancies.push({
        id: `fa_capex_sync_${yr}`,
        year: yr,
        severity: 'warning',
        category: 'FIXED_ASSETS_SYNC',
        title: `FY ${yr}: Cash Flow Purchase of PPE (${cf.purchasePPE.toLocaleString()}) != -FA Additions (${(-fa.totalAdditions).toLocaleString()})`,
        description: 'Investing cash outflow for Purchase of PPE differs from Fixed Assets Schedule additions.',
        originatingItem: 'Purchase of PPE (CapEx) / Fixed Asset Additions',
        affectedStatements: ['Cash Flow Statement', 'Fixed Assets Schedule'],
        currentValue: cf.purchasePPE,
        expectedValue: -fa.totalAdditions,
        variance: r2(cf.purchasePPE + fa.totalAdditions),
        requiresProtectedInputPermission:
          isTargetKeyProtected(buildProtectedCellKey('cf', 'purchasePPE', yr), protectedUserInputs, yrInput),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:cf_purchasePPE:${yr}`, `fa:${yr}:`]),
        recommendedGuidance: 'Align Investing CapEx outflow with Fixed Asset additions.',
      });
    }

    // 5. Income Statement Vertical Arithmetic & CF PBT Tie
    const expectedGP = r2(inc.revenue - inc.costOfSales);
    const expectedOP = r2(inc.grossProfit - inc.operatingExpenses - inc.depreciationExpense);
    const expectedPBT = r2(inc.operatingProfit + inc.interestIncome - inc.financeCost);
    const expectedNP = r2(inc.profitBeforeTax - inc.taxExpense);
    if (
      Math.abs(inc.grossProfit - expectedGP) > 0.01 ||
      Math.abs(inc.operatingProfit - expectedOP) > 0.01 ||
      Math.abs(inc.profitBeforeTax - expectedPBT) > 0.01 ||
      Math.abs(inc.netProfit - expectedNP) > 0.01
    ) {
      const protectedKeys = collectProtectedKeysForYear(yr, [`cell:income_`, `driver:${yr}:`]);
      discrepancies.push({
        id: `income_arith_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'INCOME_ARITHMETIC',
        title: `FY ${yr}: Income Statement Vertical Subtotal Mismatch`,
        description: `Calculated NPAT (${expectedNP.toLocaleString()}) differs from displayed Net Profit (${inc.netProfit.toLocaleString()}) due to conflicting subtotal/line overrides.`,
        originatingItem: 'Income Statement Subtotals / Line Items',
        affectedStatements: ['Income Statement', 'Cash Flow', 'Equity', 'Balance Sheet'],
        currentValue: inc.netProfit,
        expectedValue: expectedNP,
        variance: r2(inc.netProfit - expectedNP),
        requiresProtectedInputPermission: protectedKeys.length > 0,
        conflictingProtectedKeys: protectedKeys,
        recommendedGuidance: 'Recalculate derived subtotals or adjust changeable expense/revenue lines to restore vertical arithmetic.',
      });
    }

    if (vis('cf_pbt') && Math.abs(cf.profitBeforeTax - inc.profitBeforeTax) > 0.01) {
      discrepancies.push({
        id: `cf_pbt_sync_${yr}`,
        year: yr,
        severity: 'critical',
        category: 'INCOME_ARITHMETIC',
        title: `FY ${yr}: Cash Flow PBT (${cf.profitBeforeTax.toLocaleString()}) != Income Statement PBT (${inc.profitBeforeTax.toLocaleString()})`,
        description: 'Starting Profit Before Tax in Statement of Cash Flows does not equal Income Statement PBT.',
        originatingItem: 'Cash Flow Profit Before Tax',
        affectedStatements: ['Cash Flow Statement', 'Income Statement'],
        currentValue: cf.profitBeforeTax,
        expectedValue: inc.profitBeforeTax,
        variance: r2(cf.profitBeforeTax - inc.profitBeforeTax),
        requiresProtectedInputPermission: isTargetKeyProtected(
          buildProtectedCellKey('cf', 'profitBeforeTax', yr),
          protectedUserInputs,
          yrInput
        ),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:cf_profitBeforeTax:${yr}`]),
        recommendedGuidance: 'Sync Cash Flow Profit Before Tax with Income Statement PBT.',
      });
    }

    // 6. Inter-Period Cash Roll-Forward Continuity
    if (idx > 0) {
      const prevCf = cashFlowStatements[idx - 1];
      if (Math.abs(cf.openingCash - prevCf.closingCashCalculated) > 0.01) {
        discrepancies.push({
          id: `cf_open_roll_${yr}`,
          year: yr,
          severity: 'warning',
          category: 'INTER_PERIOD_CONSISTENCY',
          title: `FY ${yr}: Opening Cash Continuity Variance`,
          description: `Opening Cash (${cf.openingCash.toLocaleString()}) differs from FY ${prevCf.year} Closing Cash (${prevCf.closingCashCalculated.toLocaleString()}).`,
          originatingItem: 'Opening Cash and Cash Equivalents',
          affectedStatements: ['Cash Flow Statement'],
          currentValue: cf.openingCash,
          expectedValue: prevCf.closingCashCalculated,
          variance: r2(cf.openingCash - prevCf.closingCashCalculated),
          requiresProtectedInputPermission: isTargetKeyProtected(
            buildProtectedCellKey('cf', 'openingCash', yr),
            protectedUserInputs,
            yrInput
          ),
          conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:cf_openingCash:${yr}`]),
          recommendedGuidance: 'Set Opening Cash equal to prior year Closing Cash.',
        });
      }
    }

    // 7. Paired Omission Conflicts
    if (!vis('inc_depreciationExpense') && vis('cf_dep') && Math.abs(cf.adjDepreciation) > 0.01) {
      discrepancies.push({
        id: `paired_omit_dep_${yr}`,
        year: yr,
        severity: 'warning',
        category: 'PAIRED_OMISSION_OR_CONFLICT',
        title: `FY ${yr}: P&L Depreciation Omitted While Cash Flow Add-Back Active`,
        description: `P&L Depreciation is hidden/excluded, yet Cash Flow Depreciation Add-Back is ${cf.adjDepreciation.toLocaleString()}.`,
        originatingItem: 'Omitted P&L Depreciation vs CF Depreciation Add-Back',
        affectedStatements: ['Income Statement', 'Cash Flow Statement'],
        currentValue: cf.adjDepreciation,
        expectedValue: 0,
        variance: cf.adjDepreciation,
        requiresProtectedInputPermission: isTargetKeyProtected(
          buildProtectedCellKey('cf', 'adjDepreciation', yr),
          protectedUserInputs,
          yrInput
        ),
        conflictingProtectedKeys: collectProtectedKeysForYear(yr, [`cell:cf_adjDepreciation:${yr}`, `vis:inc_depreciationExpense`]),
        recommendedGuidance: 'Set CF Depreciation Add-Back to 0 when P&L Depreciation is omitted, or restore P&L Depreciation.',
      });
    }

    // 8. Projected Long-Term Loan Gradual Reduction & Cash Solvency Check
    if (yrInput.isProjected && idx > 0 && vis('bs_longTermBorrowings')) {
      const prevBs = balanceSheets[idx - 1];
      const authAdd = Math.max(0, yrInput.authorizedAdditionalBorrowings ?? 0);
      if (prevBs && bs.longTermBorrowings > prevBs.longTermBorrowings + authAdd + 0.05 && !yrInput.isScheduleLocked) {
        discrepancies.push({
          id: `proj_loan_non_decreasing_${yr}`,
          year: yr,
          severity: 'warning',
          category: 'LOAN_AMORTIZATION',
          title: `FY ${yr}: Long-Term Loan Increases Without Authorized Facility`,
          description: `Projected Long-Term Loan rises from ${prevBs.longTermBorrowings.toLocaleString()} to ${bs.longTermBorrowings.toLocaleString()} without authorized additional borrowing.`,
          originatingItem: 'Projected Long-Term Loan',
          affectedStatements: ['Balance Sheet', 'Cash Flow Statement', 'Financial Ratios'],
          currentValue: bs.longTermBorrowings,
          expectedValue: Math.max(0, r2(prevBs.longTermBorrowings - (yrInput.repaymentOfBorrowings || 0))),
          variance: r2(bs.longTermBorrowings - prevBs.longTermBorrowings),
          requiresProtectedInputPermission: isTargetKeyProtected(
            buildProtectedDriverKey(yr, 'longTermBorrowings'),
            protectedUserInputs,
            yrInput
          ),
          conflictingProtectedKeys: collectProtectedKeysForYear(yr, [
            `driver:${yr}:longTermBorrowings`,
            `cell:bs_longTermBorrowings:${yr}`,
          ]),
          recommendedGuidance:
            'Apply Gradual Long-Term Loan Amortization so Long-Term Loan decreases progressively toward 0.00 in the final projected year.',
        });
      }

      if (cf.closingCashCalculated < -0.05 && (yrInput.repaymentOfBorrowings || 0) > 0) {
        discrepancies.push({
          id: `proj_loan_cash_deficit_${yr}`,
          year: yr,
          severity: 'critical',
          category: 'LOAN_AMORTIZATION',
          title: `FY ${yr}: Negative Closing Cash (${cf.closingCashCalculated.toLocaleString()}) Under Loan Repayment`,
          description: `Available operating cash flow after CapEx and taxes cannot sustain ${yrInput.repaymentOfBorrowings.toLocaleString()} of debt repayment plus dividends without turning Closing Cash negative.`,
          originatingItem: 'Loan Repayment Capacity vs Cash Generation',
          affectedStatements: ['Cash Flow Statement', 'Balance Sheet', 'Debt Service Ratios'],
          currentValue: cf.closingCashCalculated,
          expectedValue: 0,
          variance: cf.closingCashCalculated,
          requiresProtectedInputPermission: false,
          conflictingProtectedKeys: [],
          recommendedGuidance:
            'Do NOT fabricate artificial cash flows. Extend the projection horizon, reduce Dividend Payout Ratio / CapEx, or adjust growth/margin assumptions.',
        });
      }
    }
  });

  // Final Projected Year Long-Term Loan MUST settle to 0.00 (NIL)
  const projIndices = allYearsInputs
    .map((y, idx) => ({ y, idx }))
    .filter(x => x.y.isProjected);
  if (projIndices.length > 0 && vis('bs_longTermBorrowings')) {
    const lastProj = projIndices[projIndices.length - 1];
    const finalYr = lastProj.y.year;
    const finalBs = balanceSheets[lastProj.idx];
    const finalLt = finalBs?.longTermBorrowings ?? 0;
    if (Math.abs(finalLt) > 0.05) {
      const protectedKeys = collectProtectedKeysForYear(finalYr, [
        `driver:${finalYr}:longTermBorrowings`,
        `cell:bs_longTermBorrowings:${finalYr}`,
        `driver:${finalYr}:repaymentOfBorrowings`,
        `cell:cf_repaymentOfBorrowings:${finalYr}`,
      ]);
      discrepancies.push({
        id: `proj_loan_final_not_nil_${finalYr}`,
        year: finalYr,
        severity: 'critical',
        category: 'LOAN_AMORTIZATION',
        title: `FY ${finalYr}: Final Projected Year Long-Term Loan Is ${finalLt.toLocaleString()} (Must Be 0.00 NIL)`,
        description: `Long-Term Loan in the final selected projected year (FY ${finalYr}) must gradually amortize down to 0.00 (NIL) on the Statement of Financial Position.`,
        originatingItem: 'Long-Term Loan Terminal Settlement',
        affectedStatements: ['Balance Sheet', 'Cash Flow Statement', 'Income Statement', 'Financial Ratios', 'Note 7.00'],
        currentValue: finalLt,
        expectedValue: 0,
        variance: finalLt,
        requiresProtectedInputPermission: protectedKeys.length > 0,
        conflictingProtectedKeys: protectedKeys,
        recommendedGuidance:
          'Use "Apply Gradual Amortization (Final Year = 0.00)" or run AI Recommendation to schedule realistic annual principal repayments across the selected projection horizon.',
      });
    }
  }

  return discrepancies;
}

// ---------------- APPLY USER-APPROVED AI RECONCILIATION PROPOSALS ---------------- //

export interface ApplyProposalsParams {
  proposals: AIReconciliationAdjustmentProposal[];
  allYearsInputs: YearDataInput[];
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  cellOverrides: StatementCellOverrides;
  statementConfig: StatementConfigItem[];
  assumptions: ProjectionAssumptions;
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
}

export interface ApplyProposalsResult {
  historicalYearsStore: Record<number, YearDataInput>;
  customProjectedOverrides: Record<number, YearDataInput>;
  cellOverrides: StatementCellOverrides;
  statementConfig: StatementConfigItem[];
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
  appliedCount: number;
}

export function applyApprovedReconciliationProposals(
  params: ApplyProposalsParams
): ApplyProposalsResult {
  const { proposals, allYearsInputs, assumptions } = params;
  const nextHist = { ...params.historicalYearsStore };
  const nextProj = { ...params.customProjectedOverrides };
  const nextCellOv = cloneCellOverrides(params.cellOverrides);
  let nextConfig = params.statementConfig.map(c => ({ ...c }));
  const nextProtected = { ...params.protectedUserInputs };

  const actionable = proposals.filter(p => p.status === 'approved' || p.status === 'modified');
  let appliedCount = 0;

  for (const prop of actionable) {
    const finalVal =
      prop.status === 'modified' && prop.userModifiedValue !== undefined
        ? prop.userModifiedValue
        : prop.proposedValue;
    const yr = prop.year;
    const baseYearObj =
      nextHist[yr] ||
      nextProj[yr] ||
      allYearsInputs.find(y => y.year === yr);

    // Never touch a protected key unless user explicitly approved/modified a permission-flagged proposal
    const matchingProt = findMatchingProtectedKeys(prop.targetKey, nextProtected, baseYearObj);
    if (matchingProt.length > 0 && prop.modifiesProtectedUserInput) {
      for (const pk of matchingProt) {
        if (nextProtected[pk]) {
          nextProtected[pk] = {
            ...nextProtected[pk],
            value: finalVal,
            enteredAt: new Date().toISOString(),
          };
        }
      }
    }

    if (prop.targetType === 'clear_cell_override') {
      const ovKey = `${prop.statement}_${prop.field}`;
      deleteOverrideValue(nextCellOv, ovKey, yr);
      appliedCount += 1;
      continue;
    }

    if (prop.targetType === 'custom_item') {
      nextConfig = nextConfig.map(item =>
        item.id === prop.field
          ? {
              ...item,
              customValues: {
                ...(item.customValues || {}),
                [yr]: item.sign === 'negative' ? Math.abs(finalVal) : finalVal,
              },
            }
          : item
      );
      appliedCount += 1;
      continue;
    }

    if (prop.targetType === 'fixed_asset_cell') {
      const ovKey = prop.field.startsWith('fa_') ? prop.field : `fa_${prop.field}`;
      setOverrideValue(nextCellOv, ovKey, yr, finalVal);
      appliedCount += 1;
      continue;
    }

    if (prop.targetType === 'year_driver' && baseYearObj) {
      const fieldName = prop.field as keyof YearDataInput;
      const updatedYear: YearDataInput = {
        ...baseYearObj,
        [fieldName]: fieldName === 'repaymentOfBorrowings' ? Math.abs(finalVal) : finalVal,
        ...(fieldName === 'repaymentOfBorrowings' ? { financingRepaymentBorrowings: -Math.abs(finalVal) } : {}),
      };
      if (fieldName === 'longTermBorrowings' || fieldName === 'shortTermBorrowings' || fieldName === 'repaymentOfBorrowings') {
        const yIdx = allYearsInputs.findIndex(y => y.year === yr);
        const prevY = yIdx > 0 ? allYearsInputs[yIdx - 1] : null;
        const impliedLt =
          fieldName === 'repaymentOfBorrowings' && prevY
            ? Math.max(
                0,
                r2(
                  (prevY.longTermBorrowings || 0) +
                    (baseYearObj.authorizedAdditionalBorrowings ?? 0) -
                    Math.abs(finalVal)
                )
              )
            : Math.max(0, finalVal);
        const recalc = recalculateYearOnLoanOrRateChange(updatedYear, prevY, assumptions, {
          ...(fieldName === 'shortTermBorrowings'
            ? { shortTermBorrowings: Math.max(0, finalVal), hasCustomShortTermBorrowings: true }
            : { longTermBorrowings: impliedLt, hasCustomLongTermBorrowings: true }),
          loanRateOverridePct: assumptions.loanInterestRatePct ?? 15.5,
          recalculateFinanceCostFromDebt: !baseYearObj.isScheduleLocked,
        });
        if (!recalc.isProjected) nextHist[yr] = { ...recalc, isProjected: false };
        else nextProj[yr] = recalc;
      } else {
        if (!updatedYear.isProjected) nextHist[yr] = { ...updatedYear, isProjected: false };
        else nextProj[yr] = updatedYear;
      }
      // Clear conflicting statement override if driver updated directly
      for (const alias of DRIVER_TO_CELL_ALIASES[prop.field] || []) {
        deleteOverrideValue(nextCellOv, `${alias.statement}_${alias.field}`, yr);
      }
      appliedCount += 1;
      continue;
    }

    // Default: statement_cell override
    const stmtPrefix =
      prop.statement === 'balanceSheet'
        ? 'bs'
        : prop.statement === 'cashFlow'
        ? 'cf'
        : prop.statement === 'equity'
        ? 'eq'
        : prop.statement === 'fixedAssets'
        ? 'fa'
        : 'income';
    const ovKey = `${stmtPrefix}_${prop.field}`;
    setOverrideValue(nextCellOv, ovKey, yr, finalVal);
    appliedCount += 1;
  }

  // Re-run clean verification pass for reference
  const rebuiltAllYears = allYearsInputs.map(y =>
    y.isProjected ? nextProj[y.year] || y : nextHist[y.year] || y
  );
  const faCheck = calculateScheduleOfFixedAssets(rebuiltAllYears, {
    statementConfig: nextConfig,
    cellOverrides: nextCellOv,
  });
  const incCheck = calculateIncomeStatement(rebuiltAllYears, faCheck, {
    statementConfig: nextConfig,
    cellOverrides: nextCellOv,
  });
  const cfCheck = calculateCashFlowStatement(rebuiltAllYears, incCheck, faCheck, {
    statementConfig: nextConfig,
    cellOverrides: nextCellOv,
  });
  const eqCheck = calculateEquityStatement(rebuiltAllYears, incCheck, {
    statementConfig: nextConfig,
    cellOverrides: nextCellOv,
  });
  void calculateBalanceSheet(rebuiltAllYears, eqCheck, faCheck, cfCheck, {
    statementConfig: nextConfig,
    cellOverrides: nextCellOv,
  }, incCheck);

  return {
    historicalYearsStore: nextHist,
    customProjectedOverrides: nextProj,
    cellOverrides: nextCellOv,
    statementConfig: nextConfig,
    protectedUserInputs: nextProtected,
    appliedCount,
  };
}

// ---------------- CLIENT API CALLER FOR SERVER-SIDE GEMINI RECONCILIATION ---------------- //

export async function analyzeReconciliationViaAI(params: {
  companyProfile: CompanyProfile;
  assumptions: ProjectionAssumptions;
  allYearsInputs: YearDataInput[];
  incomeStatements: IncomeStatementYear[];
  balanceSheets: BalanceSheetYear[];
  cashFlowStatements: CashFlowStatementYear[];
  equityStatements: EquityStatementYear[];
  fixedAssetsSchedule: ScheduleOfFixedAssetsYear[];
  statementConfig: StatementConfigItem[];
  cellOverrides: StatementCellOverrides;
  protectedUserInputs: Record<string, ProtectedUserInputEntry>;
  discrepancies: DetectedModelDiscrepancy[];
  recentChanges: ReconciliationChangeEvent[];
  signal?: AbortSignal;
}): Promise<AIReconciliationSessionResult> {
  const {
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
    discrepancies,
    recentChanges,
    signal,
  } = params;

  const yearSummaries = allYearsInputs.map((yrInput, idx) => {
    const inc = incomeStatements[idx];
    const bs = balanceSheets[idx];
    const cf = cashFlowStatements[idx];
    const eq = equityStatements[idx];
    const fa = fixedAssetsSchedule[idx];
    const activeCellOverridesForYear: Record<string, number> = {};
    for (const [k, map] of Object.entries(cellOverrides)) {
      if (map[yrInput.year] !== undefined) {
        activeCellOverridesForYear[k] = map[yrInput.year];
      }
    }
    return {
      year: yrInput.year,
      isProjected: yrInput.isProjected,
      isScheduleLocked: Boolean(yrInput.isScheduleLocked),
      income: inc,
      balanceSheet: bs,
      cashFlow: {
        profitBeforeTax: cf.profitBeforeTax,
        adjDepreciation: cf.adjDepreciation,
        adjAmortization: cf.adjAmortization,
        adjFinanceCost: cf.adjFinanceCost,
        adjInterestIncome: cf.adjInterestIncome,
        adjLossGainDisposal: cf.adjLossGainDisposal,
        operatingProfitBeforeWC: cf.operatingProfitBeforeWC,
        changeInInventory: cf.changeInInventory,
        changeInReceivables: cf.changeInReceivables,
        changeInOtherReceivables: cf.changeInOtherReceivables,
        changeInOtherCA: cf.changeInOtherCA ?? 0,
        changeInPayables: cf.changeInPayables,
        changeInOtherPayables: cf.changeInOtherPayables,
        incomeTaxPaid: cf.incomeTaxPaid,
        financeCostPaid: cf.financeCostPaid,
        netCashFromOperating: cf.netCashFromOperating,
        purchasePPE: cf.purchasePPE,
        salePPE: cf.salePPE,
        purchaseIntangibles: cf.purchaseIntangibles,
        interestReceived: cf.interestReceived,
        netCashFromInvesting: cf.netCashFromInvesting,
        financingProceedsShares: cf.financingProceedsShares,
        financingProceedsBorrowings: cf.financingProceedsBorrowings,
        repaymentOfBorrowings: cf.repaymentOfBorrowings,
        financingDividendsPaid: cf.financingDividendsPaid,
        netCashFromFinancing: cf.netCashFromFinancing,
        netChangeInCash: cf.netChangeInCash,
        openingCash: cf.openingCash,
        closingCashCalculated: cf.closingCashCalculated,
        balanceSheetCash: cf.balanceSheetCash,
        reconciliationDifference: cf.reconciliationDifference,
      },
      equity: eq,
      fixedAssetsTotals: {
        totalCostOpening: fa.totalCostOpening,
        totalAdditions: fa.totalAdditions,
        totalDisposals: fa.totalDisposals,
        totalCostClosing: fa.totalCostClosing,
        totalDepOpening: fa.totalDepOpening,
        totalDepCharge: fa.totalDepCharge,
        totalDepDisposals: fa.totalDepDisposals,
        totalDepClosing: fa.totalDepClosing,
        totalNetBookValue: fa.totalNetBookValue,
      },
      activeCellOverridesForYear,
    };
  });

  const protectedList = Object.values(protectedUserInputs).filter(e => e.isProtected);
  const hiddenConfigItems = statementConfig
    .filter(c => !c.isVisible)
    .map(c => ({ id: c.id, statement: c.statement, label: c.label }));
  const customItems = statementConfig
    .filter(c => c.isCustom && c.isVisible)
    .map(c => ({
      id: c.id,
      statement: c.statement,
      section: c.section,
      label: c.label,
      sign: c.sign,
      customValues: c.customValues || {},
    }));

  const response = await fetch('/api/reconciliation/analyze', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    signal,
    body: JSON.stringify({
      companyProfile: {
        companyName: companyProfile.companyName,
        entityType: companyProfile.entityType,
        accountingFramework: companyProfile.accountingFramework,
        reportingCurrency: companyProfile.reportingCurrency,
        reportingUnit: companyProfile.reportingUnit,
        financialYearEnd: companyProfile.financialYearEnd,
      },
      assumptions,
      discrepancies,
      protectedInputs: protectedList,
      hiddenConfigItems,
      customItems,
      recentChanges: recentChanges.slice(0, 10),
      yearSummaries,
    }),
  });

  const data = (await response.json()) as Record<string, unknown>;
  if (!response.ok) {
    throw new Error(
      typeof data.error === 'string'
        ? data.error
        : `AI Reconciliation failed (${response.status}).`
    );
  }

  const rawProposals = Array.isArray(data.proposals)
    ? (data.proposals as AIReconciliationAdjustmentProposal[])
    : [];
  const rawUnresolved = Array.isArray(data.unresolvedIssues)
    ? (data.unresolvedIssues as AIReconciliationUnresolvedIssue[])
    : [];

  return {
    analyzedAt: typeof data.analyzedAt === 'string' ? data.analyzedAt : new Date().toISOString(),
    modelUsed: typeof data.modelUsed === 'string' ? data.modelUsed : 'gemini-4-hydrogen',
    fallbackUsed: Boolean(data.fallbackUsed),
    summary: typeof data.summary === 'string' ? data.summary : '',
    discrepancyCountBefore: discrepancies.length,
    proposals: rawProposals.map(p => ({ ...p, status: p.status || 'pending' })),
    unresolvedIssues: rawUnresolved,
    requiresUserApproval: rawProposals.length > 0,
  };
}
