import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import type * as XlsxType from 'xlsx';

const require = createRequire(import.meta.url);
const xlsxCjs = require('xlsx') as typeof XlsxType;
const capturedWorkbooks: { filename: string; wb: XlsxType.WorkBook }[] = [];
const origWriteFile = xlsxCjs.writeFile;
xlsxCjs.writeFile = ((wb: XlsxType.WorkBook, filename: string) => {
  capturedWorkbooks.push({ filename, wb });
}) as typeof XlsxType.writeFile;

const engine = await import('./src/services/financialEngine');
const exportsMod = await import('./src/services/exportService');
import type { StatementConfigItem, StatementCellOverrides, StatementLabelOverrides, YearDataInput } from './src/types/financial';

function runPipeline(
  config: StatementConfigItem[],
  labelOverrides: StatementLabelOverrides = {},
  cellOverrides: StatementCellOverrides = {}
) {
  const baseYear = engine.INITIAL_HISTORICAL_INPUTS[engine.INITIAL_HISTORICAL_INPUTS.length - 1];
  const projectedInputs = engine.generateProjectedYears(baseYear, engine.DEFAULT_PROJECTION_ASSUMPTIONS);
  const allInputs = [...engine.INITIAL_HISTORICAL_INPUTS, ...projectedInputs].sort((a, b) => a.year - b.year);
  const opts = { statementConfig: config, cellOverrides, labelOverrides };
  const fa = engine.calculateScheduleOfFixedAssets(allInputs, opts);
  const inc = engine.calculateIncomeStatement(allInputs, fa, opts);
  const cf = engine.calculateCashFlowStatement(allInputs, inc, fa, opts);
  const eq = engine.calculateEquityStatement(allInputs, inc, opts);
  const bs = engine.calculateBalanceSheet(allInputs, eq, fa, cf, opts, inc);
  const notes = engine.generateNotesToFinancialStatements(
    engine.INITIAL_COMPANY_PROFILE,
    allInputs.map(y => y.year),
    inc,
    bs,
    cf,
    fa,
    opts
  );
  const dscr = engine.calculateDebtServiceCoverage(allInputs, inc, bs, cf);
  const prev = engine.buildPreviousFormatData(allInputs, inc, bs, cf, eq, fa, opts);
  const proj = engine.buildProjectedFormatData(allInputs, inc, bs, cf, eq, fa, opts);
  return { allInputs, fa, inc, cf, eq, bs, notes, dscr, prev, proj, labelOverrides, cellOverrides };
}

function validateFormulaCells(wb: XlsxType.WorkBook) {
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const ref = ws['!ref'];
    if (!ref) continue;
    const range = xlsxCjs.utils.decode_range(ref);
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const cell = ws[addr] as XlsxType.CellObject;
      if (cell && cell.f) {
        assert(!cell.f.includes('NaN') && !cell.f.includes('undefined') && !cell.f.includes('#REF!'), `Invalid formula ${cell.f} in ${sheetName}!${addr}`);
        const sumMatches = cell.f.matchAll(/SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)/g);
        for (const m of sumMatches) {
          const r1 = Number(m[2]);
          const r2 = Number(m[4]);
          assert(r1 <= r2 && r1 >= 1 && r2 <= range.e.r + 1, `Out-of-bounds/inverted SUM ${m[0]} in ${sheetName}!${addr} (max row ${range.e.r + 1})`);
        }
        const cellRefs = cell.f.matchAll(/\b([A-Z]+)(\d+)\b/g);
        for (const m of cellRefs) {
          const r = Number(m[2]);
          assert(r >= 1 && r <= range.e.r + 1, `Row out of bounds ${m[0]} in ${sheetName}!${addr} (max row ${range.e.r + 1})`);
        }
      }
    }
  }
}

// 1. Baseline parity test
const baseline = runPipeline(engine.DEFAULT_STATEMENT_CONFIG_ITEMS);
baseline.bs.forEach(b => {
  assert(Math.abs(b.balanceCheck) < 0.05, `Baseline BS unbalanced in ${b.year}: ${b.balanceCheck}`);
});
baseline.cf.forEach(c => {
  assert.equal(c.reconciliationStatus, 'RECONCILED', `Baseline CF not reconciled in ${c.year}`);
});

// 2. Customization test: deselect items across all 5 statements + rename labels + add custom items + cellOverrides
const customConfig: StatementConfigItem[] = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item => {
  if (
    item.id === 'inc_costOfSales' ||
    item.id === 'inc_financeCost' ||
    item.id === 'bs_tradeReceivables' ||
    item.id === 'cf_dep' ||
    item.id === 'eq_dividendsPaid' ||
    item.id === 'fa_office_equipment'
  ) {
    return { ...item, isVisible: false };
  }
  return item;
});
customConfig.push(
  {
    id: 'custom_income_royalty',
    statement: 'income',
    label: 'Royalty Grant Income',
    section: 'Non-Operating & Tax',
    isMandatory: false,
    isVisible: true,
    order: 200,
    isCustom: true,
    sign: 'positive',
    customValues: Object.fromEntries(baseline.allInputs.map(y => [y.year, 50000])),
  },
  {
    id: 'custom_income_opex_extra',
    statement: 'income',
    label: 'Custom CSR Levy',
    section: 'Operating Expenses',
    isMandatory: false,
    isVisible: true,
    order: 201,
    isCustom: true,
    sign: 'negative',
    customValues: Object.fromEntries(baseline.allInputs.map(y => [y.year, 1200])),
  },
  {
    id: 'custom_income_rev_bonus',
    statement: 'income',
    label: 'Export Rebate Revenue',
    section: 'Revenue & Gross Margin',
    isMandatory: false,
    isVisible: true,
    order: 199,
    isCustom: true,
    sign: 'positive',
    customValues: Object.fromEntries(baseline.allInputs.map(y => [y.year, 2500])),
  }
);

const labelOverrides: StatementLabelOverrides = {
  income_revenue: 'Turnover & Gross Sales',
  bs_cashAndEquivalents: 'Cash at Bank & Hand',
};

// Include both an active cell override (income_revenue) and a stale cell override on a deselected element (bs_tradeReceivables)
const cellOverrides: StatementCellOverrides = {
  income_revenue: { 2025: 90000 },
  bs_tradeReceivables: { 2025: 999999 },
};

const customized = runPipeline(customConfig, labelOverrides, cellOverrides);

const base2025 = baseline.inc.find(d => d.year === 2025)!;
const cust2025 = customized.inc.find(d => d.year === 2025)!;
assert.equal(cust2025.costOfSales, 0, 'Deselected COGS should be 0');
assert.equal(cust2025.financeCost, 0, 'Deselected Finance Cost should be 0');
assert.equal(cust2025.revenue, 92500, 'Revenue should combine override (90000) + custom revenue (2500)');
assert(cust2025.grossProfit > base2025.grossProfit, 'Gross Profit should increase when COGS deselected');
assert(cust2025.netProfit > base2025.netProfit, 'Net Profit should adjust dynamically');

// Verify Notes match Income & Balance Sheet for latest year (2040) and historical-scoped Notes (2025) even with stale override on hidden BS Trade Receivables + custom Revenue
const cust2040 = customized.inc[customized.inc.length - 1];
const note2 = customized.notes.find(n => n.noteNumber === 2)!;
assert.equal(note2.tableData?.totalRow?.values[0], cust2040.revenue.toLocaleString(), 'Note 2 current-year (2040) total must match Income Statement revenue');
const note7 = customized.notes.find(n => n.noteNumber === 7)!;
assert.equal(note7.tableData?.rows[0].values[0], '0', 'Note 7 hidden Trade Receivables must stay 0 despite stale cellOverride');

const histNotes = engine.generateNotesToFinancialStatements(
  engine.INITIAL_COMPANY_PROFILE,
  customized.inc.filter(y => !y.isProjected).map(y => y.year),
  customized.inc.filter(y => !y.isProjected),
  customized.bs.filter(y => !y.isProjected),
  customized.cf.filter(y => !y.isProjected),
  customized.fa.filter(y => !y.isProjected),
  { statementConfig: customConfig, labelOverrides, cellOverrides }
);
const histNote2 = histNotes.find(n => n.noteNumber === 2)!;
assert.equal(histNote2.tableData?.totalRow?.values[0], cust2025.revenue.toLocaleString(), 'Scoped historical Note 2 (2025) total must match Income Statement revenue (override 90000 + custom 2500)');
const histNote7 = histNotes.find(n => n.noteNumber === 7)!;
assert.equal(histNote7.tableData?.rows[0].values[0], '0', 'Scoped historical Note 7 (2025) hidden Trade Receivables must stay 0 despite stale cellOverride');

const baseBs2025 = baseline.bs.find(d => d.year === 2025)!;
const custBs2025 = customized.bs.find(d => d.year === 2025)!;
assert.equal(custBs2025.tradeReceivables, 0, 'Deselected Trade Receivables should be 0');
assert(
  Math.abs(custBs2025.balanceCheck + baseBs2025.tradeReceivables) < 0.05,
  `Expected BS balanceCheck to reflect deselected Trade Receivables (-${baseBs2025.tradeReceivables}), got ${custBs2025.balanceCheck}`
);

// Verify Note 12.00 in buildProjectedQuantNoteRows matches Projected P&L Admin & Selling Expenses
const quantNotes = engine.buildProjectedQuantNoteRows(customized.proj, { statementConfig: customConfig, labelOverrides });
const qNote12 = quantNotes.find(r => r.noteNo === '12.00')!;
const firstProj = customized.proj[0];
const expectedPlAdmin = firstProj.adminAndSellingExpenses + engine.getVisibleCustomItemsSum(customConfig, 'income', firstProj.year, 'Operating Expenses');
assert.equal(qNote12.values[0], expectedPlAdmin, 'Projected Note 12.00 must match Projected P&L Admin & Selling Expenses including custom Operating Expenses');

// Verify BS remains balanced when toggling Income Statement + FA category without dropping BS lines
const incomeOnlyCustom = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item =>
  item.id === 'inc_costOfSales' || item.id === 'fa_office_equipment' ? { ...item, isVisible: false } : item
);
const incomeRes = runPipeline(incomeOnlyCustom);
incomeRes.bs.forEach(b => {
  assert(Math.abs(b.balanceCheck) < 0.05, `Income-only customized BS unbalanced in ${b.year}: ${b.balanceCheck}`);
});

const custCf2025 = customized.cf.find(d => d.year === 2025)!;
assert.equal(custCf2025.adjDepreciation, 0, 'Deselected Depreciation add-back should be 0');
assert.equal(custCf2025.reconciliationStatus, 'RECONCILED', 'Customized CF should reconcile cleanly');

const custFa2025 = customized.fa.find(d => d.year === 2025)!;
assert(!custFa2025.categories.some(c => c.name === 'Office Equipment & Fixtures'), 'Deselected FA category must be excluded');
assert(custFa2025.totalNetBookValue < baseline.fa.find(d => d.year === 2025)!.totalNetBookValue, 'FA Total NBV must decrease');

// 3. Export workbook synchronization & formula validation
const syncOpts = { statementConfig: customConfig, labelOverrides, cellOverrides };
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  customized.inc,
  customized.bs,
  customized.cf,
  customized.eq,
  customized.fa,
  customized.notes,
  'test_complete.xlsx',
  customized.dscr,
  syncOpts
);
exportsMod.exportPreviousFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, customized.prev.slice(0, 2), customized.notes.slice(0, 5), syncOpts);
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, customized.proj, syncOpts);

assert.equal(capturedWorkbooks.length, 3, `Expected 3 captured workbooks, got ${capturedWorkbooks.length}`);

for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  if (filename === 'test_complete.xlsx') {
    const incCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['1. Income Statement']);
    const bsCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['2. Balance Sheet']);
    const cfCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['3. Cash Flows']);
    const eqCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['4. Changes in Equity']);
    const faCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['5. Fixed Assets']);
    assert(!incCsv.includes('Cost of Sales'), 'Complete Package Income Statement included deselected Cost of Sales');
    assert(!incCsv.includes('Finance Cost'), 'Complete Package Income Statement included deselected Finance Cost');
    assert(incCsv.includes('Turnover & Gross Sales'), 'Complete Package Income Statement missing custom label');
    assert(incCsv.includes('Royalty Grant Income'), 'Complete Package Income Statement missing custom row');
    assert(incCsv.includes('Custom CSR Levy'), 'Complete Package Income Statement missing custom opex row');
    assert(incCsv.includes('Export Rebate Revenue'), 'Complete Package Income Statement missing custom revenue row');
    assert(!bsCsv.includes('Trade Receivables'), 'Complete Package BS included deselected Trade Receivables');
    assert(bsCsv.includes('Cash at Bank & Hand'), 'Complete Package BS missing custom BS label');
    assert(!cfCsv.includes('Adjustments for Depreciation'), 'Complete Package CF included deselected Depreciation');
    assert(!eqCsv.includes('Dividends Paid'), 'Complete Package Equity included deselected Dividends Paid');
    assert(eqCsv.includes('TOTAL OPENING EQUITY'), 'Complete Package Equity missing TOTAL OPENING EQUITY');
    assert(!faCsv.includes('Office Equipment & Fixtures'), 'Complete Package FA included deselected FA category');
    assert(faCsv.includes('Dep. Disposals'), 'Complete Package FA missing Dep. Disposals header');
  } else if (filename.includes('Previous_Financials')) {
    const bsCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['1. Financial Position']);
    const isCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['2. Comprehensive Income']);
    const cfCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['3. Cash Flows']);
    const eqCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['4. Changes in Equity']);
    assert(isCsv.includes('Turnover & Gross Sales'), 'Previous Excel missing custom income label');
    assert(bsCsv.includes('Cash at Bank & Hand'), 'Previous Excel missing custom BS label');
    assert(!isCsv.includes('Less- Cost of Goods Sold'), 'Previous Excel included deselected COGS');
    assert(!isCsv.includes('Less: Financial Exp.'), 'Previous Excel included deselected Financial Exp');
    assert(!bsCsv.includes('Bills Receivable'), 'Previous Excel included deselected Trade Receivables');
    assert(!cfCsv.includes('Depreciation of Tangible Fixed Assets'), 'Previous Excel included deselected CF Depreciation');
    assert(!eqCsv.includes('Dividends Paid'), 'Previous Excel included deselected Dividends Paid');
  } else if (filename.includes('Projected_Financials')) {
    const bsCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['1. Financial Position']);
    const plCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['2. Profit or Loss']);
    const cfCsv = xlsxCjs.utils.sheet_to_csv(wb.Sheets['3. Cash Flows']);
    const plRowsJson = xlsxCjs.utils.sheet_to_json<(string | number)[]>(wb.Sheets['2. Profit or Loss'], { header: 1 });
    const qnRowsJson = xlsxCjs.utils.sheet_to_json<(string | number)[]>(wb.Sheets['4. Notes to Financials'], { header: 1 });
    const pl12Row = plRowsJson.find(r => r[1] === '12.00');
    const qn12Row = qnRowsJson.find(r => r[0] === '12.00');
    assert(pl12Row && qn12Row, 'Projected Excel missing Note 12.00 row');
    assert.equal(qn12Row[2], expectedPlAdmin, 'Projected Notes sheet 12.00 value mismatch with expectedPlAdmin');
    assert.equal(pl12Row[2], qn12Row[2], 'Projected P&L 12.00 value out of sync with Notes sheet 12.00');
    assert(plCsv.includes('Turnover & Gross Sales'), 'Projected Excel missing custom income label');
    assert(bsCsv.includes('Cash at Bank & Hand'), 'Projected Excel missing custom BS label');
    assert(!plCsv.includes('Cost of Goods Sold'), 'Projected Excel included deselected COGS');
    assert(!plCsv.includes('Less: Financial Expenses'), 'Projected Excel included deselected Finance Cost');
    assert(!cfCsv.includes('\nDepreciation,'), 'Projected Excel included deselected CF Depreciation');
  }
}

// 3. First Projected Year 'Loan Received' = 0 verification (Baseline & Repayment Schedule Rescheduling)
const baselineFirstProjCF = baseline.cf.find(c => c.isProjected)!;
const baselineSecondProjCF = baseline.cf.filter(c => c.isProjected)[1];
assert.equal(baselineFirstProjCF.year, 2026);
assert.equal(baselineFirstProjCF.financingProceedsBorrowings, 0, 'First projected year Section 76 proceeds must be 0');
assert(baselineSecondProjCF.financingProceedsBorrowings > 0, 'Second projected year should retain normal proceeds logic');
const baselineProjAsc = [...baseline.proj].sort((a, b) => a.year - b.year);
assert.equal(baselineProjAsc[0].year, 2026);
assert.equal(baselineProjAsc[0].cfLoanReceived, 0, 'First projected year Projected Format cfLoanReceived must be 0');
assert.equal(baselineProjAsc[0].cfRedeemLongTermDebt, -baselineFirstProjCF.repaymentOfBorrowings, 'First projected year debt redemption must equal -repaymentOfBorrowings');
assert.equal(baselineProjAsc[0].cfNetCashFinancing, baselineFirstProjCF.netCashFromFinancing, 'First projected year financing cash flow must tie out across formats');

// Verify baseline Excel Projected Financials sheet has 0 for 2026 'Loan Received'
capturedWorkbooks.length = 0;
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, baseline.proj);
const baselineProjWb = capturedWorkbooks[0].wb;
validateFormulaCells(baselineProjWb);
const baseCfJson = xlsxCjs.utils.sheet_to_json<(string | number)[]>(baselineProjWb.Sheets['3. Cash Flows'], { header: 1 });
const baseCfHeader = baseCfJson.find(r => r[0] === '1. CASH FLOW FROM OPERATING ACTIVITIES:')!;
const baseCol2026 = baseCfHeader.indexOf(2026);
const baseLoanRecRow = baseCfJson.find(r => r[0] === 'Loan Received')!;
assert(baseCol2026 > 0 && baseLoanRecRow, 'Baseline Projected Excel missing 2026 column or Loan Received row');
assert.equal(baseLoanRecRow[baseCol2026], 0, 'Baseline Projected Excel 2026 Loan Received must be 0');

// Verify Repayment Schedule implemented in first projected year (existing loan proposed for rescheduling)
const reschedHistStore = Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(i => [i.year, i]));
const reschedResult = engine.implementRepaymentScheduleIntoModel({
  schedule: {
    fileName: 'Rescheduling_Schedule.pdf',
    fileType: 'pdf',
    rows: [],
    annualSummaries: [
      {
        financialYear: 2026,
        installmentCount: 12,
        totalProfit: 280000,
        totalPrincipal: 300000,
        totalInstallment: 580000,
        openingBalance: 2430778.97,
        closingBalance: 2130778.97,
        disbursementAmount: 2430778.97,
      },
      {
        financialYear: 2027,
        installmentCount: 12,
        totalProfit: 250000,
        totalPrincipal: 350000,
        totalInstallment: 600000,
        openingBalance: 2130778.97,
        closingBalance: 1780778.97,
        disbursementAmount: 0,
      },
    ],
    metadata: {
      investmentMade: 2430778.97,
      disbursementDate: '01/01/2026',
      firstInstallmentDate: '01/02/2026',
      expiryDate: '01/01/2032',
      interval: 'Monthly',
      numberOfInstallments: 96,
      dateFormatDetected: 'DD/MM/YYYY',
    },
    grandTotalProfit: 530000,
    grandTotalPrincipal: 650000,
    grandTotalInstallment: 1180000,
    isValid: true,
    validationWarnings: [],
  },
  historicalYearsStore: reschedHistStore,
  customProjectedOverrides: {},
  assumptions: engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const reschedOrdered = [
  ...(reschedResult.assumptions.selectedHistoricalYears || []).map(y => reschedResult.historicalYearsStore[y]),
  ...(reschedResult.assumptions.selectedProjectedYears || []).map(y => reschedResult.customProjectedOverrides[y]),
];
const rFa = engine.calculateScheduleOfFixedAssets(reschedOrdered);
const rInc = engine.calculateIncomeStatement(reschedOrdered, rFa);
const rCf = engine.calculateCashFlowStatement(reschedOrdered, rInc, rFa);
const rEq = engine.calculateEquityStatement(reschedOrdered, rInc);
const rBs = engine.calculateBalanceSheet(reschedOrdered, rEq, rFa, rCf, undefined, rInc);
const rProj = engine.buildProjectedFormatData(reschedOrdered, rInc, rBs, rCf, rEq, rFa);
const rProjAsc = [...rProj].sort((a, b) => a.year - b.year);
const rFirstCF = rCf.find(c => c.isProjected)!;
assert.equal(rFirstCF.year, 2026);
assert.equal(rFirstCF.financingProceedsBorrowings, 0, 'Rescheduled Year 1 Section 76 proceeds must be 0');
assert.equal(rFirstCF.reconciliationStatus, 'RECONCILED', 'Rescheduled Year 1 CF must be reconciled');
assert(Math.abs(rBs.find(b => b.year === 2026)!.balanceCheck) < 0.05, 'Rescheduled Year 1 BS must balance');
assert.equal(rProjAsc[0].cfLoanReceived, 0, 'Rescheduled Year 1 Projected Format cfLoanReceived must be 0');
assert.equal(rProjAsc[0].cfRedeemLongTermDebt, -300000, 'Rescheduled Year 1 debt redemption must match exact scheduled principal');
assert.equal(rProjAsc[0].cfNetCashFinancing, rFirstCF.netCashFromFinancing, 'Rescheduled Year 1 financing CF must tie out');
assert.equal(rProjAsc[0].totalAssets, rProjAsc[0].totalEquityAndLiabilities, 'Rescheduled Year 1 Projected BS must balance');

// 4. Realistic and non-uniform proportional allocation & deterministic repeatability checks
const baseYearInput = engine.INITIAL_HISTORICAL_INPUTS[engine.INITIAL_HISTORICAL_INPUTS.length - 1];
const projRepeat1 = engine.generateProjectedYears(baseYearInput, engine.DEFAULT_PROJECTION_ASSUMPTIONS);
const projRepeat2 = engine.generateProjectedYears(baseYearInput, engine.DEFAULT_PROJECTION_ASSUMPTIONS);
assert.deepEqual(projRepeat1, projRepeat2, 'Projected engine output must be 100% deterministic across calls');

const pctGrowth = (curr: number, prev: number) => Number((((curr - prev) / Math.max(1, Math.abs(prev))) * 100).toFixed(2));
const baseAsc = [...baseline.allInputs].sort((a, b) => a.year - b.year);
const revYoyRates = new Set<number>();
const cosYoyRates = new Set<number>();
const opexYoyRates = new Set<number>();
const invYoyRates = new Set<number>();
const recYoyRates = new Set<number>();
const payYoyRates = new Set<number>();

for (let i = 1; i < baseAsc.length; i++) {
  const c = baseAsc[i];
  const p = baseAsc[i - 1];
  if (!c.isProjected) continue;
  const rPct = pctGrowth(c.salesRevenue, p.salesRevenue);
  const cPct = pctGrowth(c.costOfSales, p.costOfSales);
  const oPct = pctGrowth(c.operatingExpenses, p.operatingExpenses);
  const iPct = pctGrowth(c.closingInventory, p.closingInventory);
  const dPct = pctGrowth(c.tradeReceivables, p.tradeReceivables);
  const pPct = pctGrowth(c.tradePayables, p.tradePayables);
  revYoyRates.add(rPct);
  cosYoyRates.add(cPct);
  opexYoyRates.add(oPct);
  invYoyRates.add(iPct);
  recYoyRates.add(dPct);
  payYoyRates.add(pPct);

  if (c.year >= 2028 && c.year <= 2035) {
    const distinctComponentRates = new Set([rPct, cPct, oPct, iPct, dPct, pPct]);
    assert(
      distinctComponentRates.size >= 4,
      `Expected varied component YoY rates in ${c.year}, got ${Array.from(distinctComponentRates).join(', ')}`
    );
  }
}

assert(revYoyRates.size >= 5, `Expected varied annual revenue growth rates, got ${Array.from(revYoyRates).join(', ')}`);
assert(cosYoyRates.size >= 5, `Expected varied annual COGS growth rates, got ${Array.from(cosYoyRates).join(', ')}`);
assert(opexYoyRates.size >= 5, `Expected varied annual OpEx growth rates, got ${Array.from(opexYoyRates).join(', ')}`);
assert(invYoyRates.size >= 5, `Expected varied annual inventory growth rates, got ${Array.from(invYoyRates).join(', ')}`);
assert(recYoyRates.size >= 5, `Expected varied annual receivable growth rates, got ${Array.from(recYoyRates).join(', ')}`);
assert(payYoyRates.size >= 5, `Expected varied annual payable growth rates, got ${Array.from(payYoyRates).join(', ')}`);

// Fixed Asset Schedule category-level horizontal roll-forward & vertical sum integrity
for (const faRow of baseline.fa) {
  let sumOp = 0;
  let sumAdd = 0;
  let sumDisp = 0;
  let sumCl = 0;
  let sumDepOp = 0;
  let sumDepChg = 0;
  let sumDepDisp = 0;
  let sumDepCl = 0;
  for (const cat of faRow.categories) {
    assert(Math.abs(cat.costOpening + cat.additions - cat.disposals - cat.costClosing) < 0.05, `FA horizontal cost tie failed in ${faRow.year} (${cat.name})`);
    assert(Math.abs(cat.depOpening + cat.depCharge - cat.depDisposals - cat.depClosing) < 0.05, `FA horizontal dep tie failed in ${faRow.year} (${cat.name})`);
    sumOp += cat.costOpening;
    sumAdd += cat.additions;
    sumDisp += cat.disposals;
    sumCl += cat.costClosing;
    sumDepOp += cat.depOpening;
    sumDepChg += cat.depCharge;
    sumDepDisp += cat.depDisposals;
    sumDepCl += cat.depClosing;
  }
  assert(Math.abs(sumOp - faRow.totalCostOpening) < 0.05, `FA vertical opening cost mismatch in ${faRow.year}`);
  assert(Math.abs(sumAdd - faRow.totalAdditions) < 0.05, `FA vertical additions mismatch in ${faRow.year}`);
  assert(Math.abs(sumDisp - faRow.totalDisposals) < 0.05, `FA vertical disposals mismatch in ${faRow.year}`);
  assert(Math.abs(sumCl - faRow.totalCostClosing) < 0.05, `FA vertical closing cost mismatch in ${faRow.year}`);
  assert(Math.abs(sumDepOp - faRow.totalDepOpening) < 0.05, `FA vertical opening dep mismatch in ${faRow.year}`);
  assert(Math.abs(sumDepChg - faRow.totalDepCharge) < 0.05, `FA vertical dep charge mismatch in ${faRow.year}`);
  assert(Math.abs(sumDepDisp - faRow.totalDepDisposals) < 0.05, `FA vertical dep disposals mismatch in ${faRow.year}`);
  assert(Math.abs(sumDepCl - faRow.totalDepClosing) < 0.05, `FA vertical closing dep mismatch in ${faRow.year}`);
}

// Notes disaggregation sums cleanly & varies weights between current and prior year
for (const nn of [2, 3, 4, 6, 7, 8]) {
  const note = baseline.notes.find(n => n.noteNumber === nn)!;
  const rows = note.tableData?.rows || [];
  const tot = note.tableData?.totalRow!;
  const parseNum = (s: string) => Number(String(s).replace(/,/g, ''));
  const sum0 = rows.reduce((acc, r) => acc + parseNum(r.values[0]), 0);
  const sum1 = rows.reduce((acc, r) => acc + parseNum(r.values[1]), 0);
  const tot0 = parseNum(tot.values[0]);
  const tot1 = parseNum(tot.values[1]);
  assert.equal(sum0, tot0, `Note ${nn} current-year breakdown sum must match totalRow`);
  assert.equal(sum1, tot1, `Note ${nn} prior-year breakdown sum must match totalRow`);
  const firstShare0 = parseNum(rows[0].values[0]) / Math.max(1, tot0);
  const firstShare1 = parseNum(rows[0].values[1]) / Math.max(1, tot1);
  assert(Math.abs(firstShare0 - firstShare1) > 0.001, `Note ${nn} current and prior year disaggregation shares should vary naturally`);
}

// Rescheduled model multi-year integrity & DSCR headroom
assert(reschedResult.minEbitdaDscr >= 1.25, `Expected healthy EBITDA DSCR >= 1.25, got ${reschedResult.minEbitdaDscr}`);
rBs.forEach(b => assert(Math.abs(b.balanceCheck) < 0.05, `Rescheduled BS unbalanced in ${b.year}: ${b.balanceCheck}`));
rCf.forEach(c => assert.equal(c.reconciliationStatus, 'RECONCILED', `Rescheduled CF unreconciled in ${c.year}`));

// 5. Mandatory inclusion of 'Repayment of Borrowings & Financing' & Automatic omission of nil-value fields
const baseCfCsv = xlsxCjs.utils.sheet_to_csv(baselineProjWb.Sheets['3. Cash Flows']);
const baseProjBsCsv = xlsxCjs.utils.sheet_to_csv(baselineProjWb.Sheets['1. Financial Position']);
assert(
  baseCfCsv.includes('Repayment of Borrowings & Financing'),
  'Baseline Projected Excel Cash Flows must include Repayment of Borrowings & Financing'
);
assert(
  !baseCfCsv.includes('To Redeem Long Term Debt'),
  'Legacy label To Redeem Long Term Debt must not appear in Projected Excel Cash Flows'
);
const baseRepayRow = baseCfJson.find(r => r[0] === 'Repayment of Borrowings & Financing')!;
assert(baseRepayRow, 'Missing Repayment of Borrowings & Financing row in Projected Excel');
assert.equal(
  baseRepayRow[baseCol2026],
  -baselineFirstProjCF.repaymentOfBorrowings,
  'Projected Excel 2026 Repayment of Borrowings & Financing must equal -repaymentOfBorrowings'
);
const baseCol2027 = baseCfHeader.indexOf(2027);
assert.equal(
  baseRepayRow[baseCol2027],
  -baselineSecondProjCF.repaymentOfBorrowings,
  'Projected Excel 2027 Repayment of Borrowings & Financing must be gross (-repaymentOfBorrowings), not netted against loan proceeds'
);
assert.equal(
  baseLoanRecRow[baseCol2027],
  baselineSecondProjCF.financingProceedsBorrowings,
  'Projected Excel 2027 Loan Received must show gross proceeds'
);

// Nil-value fields must be omitted in Projected Excel
for (const nilLabel of [
  'Increase/(Decrease) in Current Liabilities',
  'Preliminary Expenses',
  'Purchase Investment In Debt Or Securities',
  'Issuance Of Debt (Bond & Notes)',
  'Issuance Of Bonds Payable',
  'To Stockholders as Dividend',
  'Additional Capital',
]) {
  assert(!baseCfCsv.includes(nilLabel), `Nil-value Cash Flow row "${nilLabel}" should be omitted in Projected Excel`);
}
assert(!baseProjBsCsv.includes('Additional Capital'), 'Nil-value Additional Capital should be omitted in Projected Balance Sheet');

// Verify Word/PDF row builders match Excel rules
const { cfRows: baseProjTextCf, bsRows: baseProjTextBs, quantNotesRows: baseQuantNotes } =
  exportsMod.buildProjectedTextTables(baseline.proj);
assert(
  baseProjTextCf.some(r => r[0] === 'Repayment of Borrowings & Financing'),
  'Projected Word/PDF cfRows must include Repayment of Borrowings & Financing'
);
assert(
  !baseProjTextCf.some(r => String(r[0]).includes('To Redeem Long Term Debt')),
  'Projected Word/PDF cfRows must not contain legacy label'
);
assert(
  !baseProjTextCf.some(r => r[0] === 'Issuance Of Debt (Bond & Notes)' || r[0] === 'Preliminary Expenses'),
  'Projected Word/PDF cfRows must omit nil rows'
);
assert(
  !baseProjTextBs.some(r => r[0] === 'Additional Capital'),
  'Projected Word/PDF bsRows must omit nil Additional Capital'
);
// Quantitative notes filter nil detail rows (exclude header/spacer rows whose value cells are '')
assert(
  !baseQuantNotes.some(r => r.slice(2).some(v => v !== '') && r.slice(2).every(v => exportsMod.isNilExportValue(v))),
  'Quantitative Notes Word/PDF/Excel should omit completely nil numeric lines'
);

// Verify Section 76 Complete Package (baseline) omits nil detail lines while preserving Repayment of Borrowings & Financing
capturedWorkbooks.length = 0;
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  baseline.inc,
  baseline.bs,
  baseline.cf,
  baseline.eq,
  baseline.fa,
  baseline.notes,
  'baseline_complete.xlsx',
  baseline.dscr
);
const baseCompWb = capturedWorkbooks[0].wb;
validateFormulaCells(baseCompWb);
const baseCompCfCsv = xlsxCjs.utils.sheet_to_csv(baseCompWb.Sheets['3. Cash Flows']);
assert(
  baseCompCfCsv.includes('Repayment of Borrowings & Financing'),
  'Section 76 Complete Excel must include Repayment of Borrowings & Financing'
);
assert(
  !baseCompCfCsv.includes('Purchase of Intangible Assets') && !baseCompCfCsv.includes('Dividends Received'),
  'Section 76 Complete Excel must omit all-zero detail lines'
);
const syncCfRows = exportsMod.buildSyncCashFlowTextRows(baseline.cf);
assert(
  syncCfRows.some(r => r[0] === 'Repayment of Borrowings & Financing'),
  'Section 76 Word/PDF cfRows must include Repayment of Borrowings & Financing'
);
assert(
  !syncCfRows.some(r => r[0] === 'Purchase of Intangible Assets' || r[0] === 'Dividends Received'),
  'Section 76 Word/PDF cfRows must omit all-zero detail lines'
);

// Verify Rescheduled Projected Export reflects exact rescheduled -300000 repayment
capturedWorkbooks.length = 0;
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, rProj);
const reschedProjWb = capturedWorkbooks[0].wb;
validateFormulaCells(reschedProjWb);
const reschedCfJson = xlsxCjs.utils.sheet_to_json<(string | number)[]>(reschedProjWb.Sheets['3. Cash Flows'], { header: 1 });
const reschedHdr = reschedCfJson.find(r => r[0] === '1. CASH FLOW FROM OPERATING ACTIVITIES:')!;
const reschedCol2026 = reschedHdr.indexOf(2026);
const reschedRepayRow = reschedCfJson.find(r => r[0] === 'Repayment of Borrowings & Financing')!;
assert.equal(reschedRepayRow[reschedCol2026], -300000, 'Rescheduled Projected Excel 2026 repayment must equal -300000');

// 6. PRECEDENCE TEST: Even when Repayment of Borrowings & Financing is 0 across all exported years (or deselected),
// it MUST still appear in downloaded Cash Flows, while nil-value items (e.g., 1-year 2026 Loan Received = 0 & empty Inflows header) ARE omitted!
const singleZeroProj = baseline.proj
  .filter(d => d.year === 2026)
  .map(d => ({
    ...d,
    cfLoanReceived: 0,
    cfRedeemLongTermDebt: 0,
    cfNetCashFinancing: 0,
    cfSalePPE: 0,
    cfPurchasePPE: 0,
    cfNetCashInvesting: 0,
  }));
capturedWorkbooks.length = 0;
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, singleZeroProj);
const zeroPrecedenceWb = capturedWorkbooks[0].wb;
validateFormulaCells(zeroPrecedenceWb);
const zeroCfJson = xlsxCjs.utils.sheet_to_json<(string | number)[]>(zeroPrecedenceWb.Sheets['3. Cash Flows'], { header: 1 });
const zeroCfCsv = xlsxCjs.utils.sheet_to_csv(zeroPrecedenceWb.Sheets['3. Cash Flows']);
const zeroRepayRow = zeroCfJson.find(r => r[0] === 'Repayment of Borrowings & Financing');
assert(zeroRepayRow, 'PRECEDENCE FAILED: Repayment of Borrowings & Financing must appear even when all values are 0');
assert.equal(zeroRepayRow[1], 0, 'Zero-repayment row must display 0 when nil');
assert(!zeroCfCsv.includes('Loan Received'), 'Nil 1-year 2026 Loan Received (0) must be omitted');
// Since Investing has no inflows or outflows and Financing has no inflows in singleZeroProj, 'Inflows:' must not appear at all!
assert(!zeroCfCsv.includes('Inflows:'), 'Empty Inflows: subheader must be omitted when no inflow items exist');

const { cfRows: zeroTextCf } = exportsMod.buildProjectedTextTables(singleZeroProj);
assert(
  zeroTextCf.some(r => r[0] === 'Repayment of Borrowings & Financing' && r[1] === 0),
  'Projected Word/PDF cfRows must retain Repayment of Borrowings & Financing even when value is 0'
);
assert(!zeroTextCf.some(r => r[0] === 'Loan Received' || r[0] === 'Inflows:'), 'Projected Word/PDF cfRows must omit nil Loan Received and empty Inflows:');

// Precedence even when cf_borrow_repay is deselected in StatementConfig
const deselectedRepayCfg = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item =>
  item.id === 'cf_borrow_repay' ? { ...item, isVisible: false } : item
);
const deselectedRes = runPipeline(deselectedRepayCfg);
const syncZeroRows = exportsMod.buildSyncCashFlowTextRows(deselectedRes.cf, { statementConfig: deselectedRepayCfg });
assert(
  syncZeroRows.some(r => r[0] === 'Repayment of Borrowings & Financing'),
  'PRECEDENCE FAILED: Section 76 Word/PDF must include Repayment of Borrowings & Financing even when deselected'
);

// 7. Irregular & Non-Uniform Proportional Variations (>= 1.2 percentage point minimum spread & natural ups/downs)
const baseYoyPct = (curr: number, prev: number) => ((curr - prev) / Math.max(1, Math.abs(prev))) * 100;
const basePairs: [string, (i: number) => number, (i: number) => number][] = [
  ['Revenue vs COGS', i => baseYoyPct(baseline.inc[i].revenue, baseline.inc[i - 1].revenue), i => baseYoyPct(baseline.inc[i].costOfSales, baseline.inc[i - 1].costOfSales)],
  ['Revenue vs OpEx', i => baseYoyPct(baseline.inc[i].revenue, baseline.inc[i - 1].revenue), i => baseYoyPct(baseline.inc[i].operatingExpenses, baseline.inc[i - 1].operatingExpenses)],
  ['COGS vs OpEx', i => baseYoyPct(baseline.inc[i].costOfSales, baseline.inc[i - 1].costOfSales), i => baseYoyPct(baseline.inc[i].operatingExpenses, baseline.inc[i - 1].operatingExpenses)],
  ['Revenue vs Net Profit', i => baseYoyPct(baseline.inc[i].revenue, baseline.inc[i - 1].revenue), i => baseYoyPct(baseline.inc[i].netProfit, baseline.inc[i - 1].netProfit)],
  ['Inventory vs COGS', i => baseYoyPct(baseline.bs[i].closingInventory, baseline.bs[i - 1].closingInventory), i => baseYoyPct(baseline.inc[i].costOfSales, baseline.inc[i - 1].costOfSales)],
  ['Inventory vs Trade Receivables', i => baseYoyPct(baseline.bs[i].closingInventory, baseline.bs[i - 1].closingInventory), i => baseYoyPct(baseline.bs[i].tradeReceivables, baseline.bs[i - 1].tradeReceivables)],
  ['Trade Receivables vs Other Receivables', i => baseYoyPct(baseline.bs[i].tradeReceivables, baseline.bs[i - 1].tradeReceivables), i => baseYoyPct(baseline.bs[i].otherReceivables, baseline.bs[i - 1].otherReceivables)],
  ['Trade Receivables vs Other Current Assets', i => baseYoyPct(baseline.bs[i].tradeReceivables, baseline.bs[i - 1].tradeReceivables), i => baseYoyPct(baseline.bs[i].otherCurrentAssets, baseline.bs[i - 1].otherCurrentAssets)],
  ['Other Receivables vs Other Current Assets', i => baseYoyPct(baseline.bs[i].otherReceivables, baseline.bs[i - 1].otherReceivables), i => baseYoyPct(baseline.bs[i].otherCurrentAssets, baseline.bs[i - 1].otherCurrentAssets)],
  ['Trade Payables vs Other Payables', i => baseYoyPct(baseline.bs[i].tradePayables, baseline.bs[i - 1].tradePayables), i => baseYoyPct(baseline.bs[i].otherPayables, baseline.bs[i - 1].otherPayables)],
  ['Trade Payables vs COGS', i => baseYoyPct(baseline.bs[i].tradePayables, baseline.bs[i - 1].tradePayables), i => baseYoyPct(baseline.inc[i].costOfSales, baseline.inc[i - 1].costOfSales)],
  ['Finance Cost vs Repayment of Borrowings', i => baseYoyPct(baseline.inc[i].financeCost, baseline.inc[i - 1].financeCost), i => baseYoyPct(baseAsc[i].repaymentOfBorrowings, baseAsc[i - 1].repaymentOfBorrowings)],
  ['Net Profit vs Dividends Paid', i => baseYoyPct(baseline.inc[i].netProfit, baseline.inc[i - 1].netProfit), i => baseYoyPct(baseAsc[i].dividendsPaid, baseAsc[i - 1].dividendsPaid)],
  ['Capex Additions vs Disposals', i => baseYoyPct(baseline.fa[i].totalAdditions, baseline.fa[i - 1].totalAdditions), i => baseYoyPct(baseline.fa[i].totalDisposals, baseline.fa[i - 1].totalDisposals)],
  ['Gross Fixed Assets vs Depreciation', i => baseYoyPct(baseAsc[i].fixedAssetsGross, baseAsc[i - 1].fixedAssetsGross), i => baseYoyPct(baseline.inc[i].depreciationExpense, baseline.inc[i - 1].depreciationExpense)],
];

for (let i = 3; i < baseAsc.length; i++) {
  assert(baseAsc[i].isProjected, `Expected projected year at index ${i}`);
  for (const [label, fnA, fnB] of basePairs) {
    const spread = Math.abs(fnA(i) - fnB(i));
    assert(
      spread >= 1.2,
      `Baseline ${label} in ${baseAsc[i].year} spread ${spread.toFixed(2)}pp < 1.2pp`
    );
  }
}

// Verify natural ups and downs (both positive increases and negative decreases) across projected years
const projIndicesBase = baseAsc.map((y, idx) => ({ y, idx })).filter(e => e.y.isProjected).map(e => e.idx);
const checkHasBothUpAndDown = (name: string, seriesFn: (i: number) => number) => {
  const rates = projIndicesBase.map(i => seriesFn(i));
  assert(rates.some(r => r > 1.0), `${name} must include realistic growth years`);
  assert(rates.some(r => r < -0.5), `${name} must include realistic contraction/reduction years`);
};
checkHasBothUpAndDown('Sales Revenue', i => baseYoyPct(baseline.inc[i].revenue, baseline.inc[i - 1].revenue));
checkHasBothUpAndDown('Cost of Sales', i => baseYoyPct(baseline.inc[i].costOfSales, baseline.inc[i - 1].costOfSales));
checkHasBothUpAndDown('Operating Expenses', i => baseYoyPct(baseline.inc[i].operatingExpenses, baseline.inc[i - 1].operatingExpenses));
checkHasBothUpAndDown('Net Profit', i => baseYoyPct(baseline.inc[i].netProfit, baseline.inc[i - 1].netProfit));
checkHasBothUpAndDown('Closing Inventory', i => baseYoyPct(baseline.bs[i].closingInventory, baseline.bs[i - 1].closingInventory));
checkHasBothUpAndDown('Trade Receivables', i => baseYoyPct(baseline.bs[i].tradeReceivables, baseline.bs[i - 1].tradeReceivables));
checkHasBothUpAndDown('Other Receivables', i => baseYoyPct(baseline.bs[i].otherReceivables, baseline.bs[i - 1].otherReceivables));
checkHasBothUpAndDown('Other Current Assets', i => baseYoyPct(baseline.bs[i].otherCurrentAssets, baseline.bs[i - 1].otherCurrentAssets));
checkHasBothUpAndDown('Trade Payables', i => baseYoyPct(baseline.bs[i].tradePayables, baseline.bs[i - 1].tradePayables));
checkHasBothUpAndDown('Dividends Paid', i => baseYoyPct(baseAsc[i].dividendsPaid, baseAsc[i - 1].dividendsPaid));
checkHasBothUpAndDown('Capex Additions', i => baseYoyPct(baseline.fa[i].totalAdditions, baseline.fa[i - 1].totalAdditions));

// Projected Note 11 direct expenses also maintain >= 1.2pp spread between components
for (let i = 1; i < baselineProjAsc.length; i++) {
  const c = baselineProjAsc[i];
  const p = baselineProjAsc[i - 1];
  const directRates = [
    baseYoyPct(c.note11LabourWages, p.note11LabourWages),
    baseYoyPct(c.note11ElectricityBill, p.note11ElectricityBill),
    baseYoyPct(c.note11CarriageInward, p.note11CarriageInward),
    baseYoyPct(c.note11OtherDirectExpenses, p.note11OtherDirectExpenses),
  ];
  for (let a = 0; a < directRates.length; a++) {
    for (let b = a + 1; b < directRates.length; b++) {
      assert(
        Math.abs(directRates[a] - directRates[b]) >= 1.2,
        `Note 11 direct expenses spread < 1.2pp in ${c.year}: ${directRates.map(r => r.toFixed(2)).join(', ')}`
      );
    }
  }
}

// Verify Rescheduled model preserves exact schedule locks AND >= 1.2pp spread across non-locked pairs
for (let i = 3; i < reschedOrdered.length; i++) {
  const rPairs: [string, number, number][] = [
    ['Revenue vs COGS', baseYoyPct(rInc[i].revenue, rInc[i - 1].revenue), baseYoyPct(rInc[i].costOfSales, rInc[i - 1].costOfSales)],
    ['Revenue vs OpEx', baseYoyPct(rInc[i].revenue, rInc[i - 1].revenue), baseYoyPct(rInc[i].operatingExpenses, rInc[i - 1].operatingExpenses)],
    ['COGS vs OpEx', baseYoyPct(rInc[i].costOfSales, rInc[i - 1].costOfSales), baseYoyPct(rInc[i].operatingExpenses, rInc[i - 1].operatingExpenses)],
    ['Inventory vs COGS', baseYoyPct(rBs[i].closingInventory, rBs[i - 1].closingInventory), baseYoyPct(rInc[i].costOfSales, rInc[i - 1].costOfSales)],
    ['Trade Receivables vs Other Receivables', baseYoyPct(rBs[i].tradeReceivables, rBs[i - 1].tradeReceivables), baseYoyPct(rBs[i].otherReceivables, rBs[i - 1].otherReceivables)],
    ['Trade Payables vs Other Payables', baseYoyPct(rBs[i].tradePayables, rBs[i - 1].tradePayables), baseYoyPct(rBs[i].otherPayables, rBs[i - 1].otherPayables)],
    ['Capex Additions vs Disposals', baseYoyPct(rFa[i].totalAdditions, rFa[i - 1].totalAdditions), baseYoyPct(rFa[i].totalDisposals, rFa[i - 1].totalDisposals)],
    ['Gross FA vs Depreciation', baseYoyPct(reschedOrdered[i].fixedAssetsGross, reschedOrdered[i - 1].fixedAssetsGross), baseYoyPct(rInc[i].depreciationExpense, rInc[i - 1].depreciationExpense)],
  ];
  for (const [label, a, b] of rPairs) {
    assert(
      Math.abs(a - b) >= 1.2,
      `Rescheduled ${label} in ${reschedOrdered[i].year} spread ${Math.abs(a - b).toFixed(2)}pp < 1.2pp`
    );
  }
}

// 8. Enhancement Verifications:
// (A) Two Financial Year-End Options ('June 30' & 'December 31')
const juneProfile = { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'June 30' as const };
const decProfile = { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' as const };
const junePrev = engine.buildPreviousFormatData(
  baseline.allInputs,
  baseline.inc,
  baseline.bs,
  baseline.cf,
  baseline.eq,
  baseline.fa,
  undefined,
  'June 30'
);
assert(junePrev.every(p => p.dateLabel.startsWith('30.06.')), 'June 30 Previous Format must use 30.06.YYYY date labels');
const decPrev = engine.buildPreviousFormatData(
  baseline.allInputs,
  baseline.inc,
  baseline.bs,
  baseline.cf,
  baseline.eq,
  baseline.fa,
  undefined,
  'December 31'
);
assert(decPrev.every(p => p.dateLabel.startsWith('31.12.')), 'December 31 Previous Format must use 31.12.YYYY date labels');

const { rebuildScheduleSummaries } = await import('./src/services/repaymentScheduleParser');
const sampleRows = [
  { id: 'r1', installmentNo: 1, eventType: 'Installment', emiDateRaw: '15/09/2025', emiDateISO: '2025-09-15', financialYear: 2025, instPrincipal: 100000, instProfit: 50000, gestationPayment: 0, overdueGestation: 0, overdueProfit: 0, balance: 900000, totalInstallment: 150000 },
  { id: 'r2', installmentNo: 2, eventType: 'Installment', emiDateRaw: '15/05/2026', emiDateISO: '2026-05-15', financialYear: 2026, instPrincipal: 105000, instProfit: 45000, gestationPayment: 0, overdueGestation: 0, overdueProfit: 0, balance: 795000, totalInstallment: 150000 },
];
const sampleMeta = {
  sourceFileName: 'test_schedule.pdf',
  parserMethod: 'pdf-text' as const,
  investmentMade: 1000000,
  disbursementDate: '01/07/2025',
  firstInstallmentDate: '15/09/2025',
  expiryDate: '15/05/2026',
  interval: 'Monthly',
  numberOfInstallments: 2,
  dateFormatDetected: 'DD/MM/YYYY' as const,
  uploadedAt: '2026-01-01T00:00:00.000Z',
};
const juneRebuilt = rebuildScheduleSummaries(sampleRows, sampleMeta, 'June 30', [2025, 2026]);
assert.equal(juneRebuilt.annualSummaries.length, 1, 'June 30 FY should combine Sep 2025 and May 2026 into FY 2026');
assert.equal(juneRebuilt.annualSummaries[0].financialYear, 2026);
assert.equal(juneRebuilt.annualSummaries[0].totalPrincipal, 205000);
const decRebuilt = rebuildScheduleSummaries(sampleRows, sampleMeta, 'December 31', [2025, 2026]);
assert.equal(decRebuilt.annualSummaries.length, 2, 'December 31 FY should separate Sep 2025 (FY 2025) and May 2026 (FY 2026)');

const juneNotes = engine.generateNotesToFinancialStatements(
  juneProfile,
  baseline.allInputs.map(y => y.year),
  baseline.inc,
  baseline.bs,
  baseline.cf,
  baseline.fa
);
capturedWorkbooks.length = 0;
exportsMod.exportPreviousFinancialsExcel(juneProfile, junePrev.slice(0, 2), juneNotes);
exportsMod.exportProjectedFinancialsExcel(juneProfile, baseline.proj);
exportsMod.exportCompletePackageExcel(juneProfile, baseline.inc, baseline.bs, baseline.cf, baseline.eq, baseline.fa, juneNotes, 'june_complete.xlsx');
for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  const allSheetsText = wb.SheetNames.map(n => xlsxCjs.utils.sheet_to_csv(wb.Sheets[n])).join('\n');
  assert(!allSheetsText.includes('31 December') && !allSheetsText.includes('31st December') && !allSheetsText.includes('31.12.'), `June 30 export ${filename} leaked December dates`);
  assert(allSheetsText.includes('June') || allSheetsText.includes('30.06.'), `June 30 export ${filename} missing June 30 dates`);
}

// (B) Year-Wise Editable Long-Term Borrowings (Historical + Projected + Zero value)
const ltModifiedInputs = baseline.allInputs.map((y, idx) => {
  if (y.year === 2024) {
    return engine.deriveDependentFinancials(
      y,
      idx > 0 ? baseline.allInputs[idx - 1] : null,
      engine.DEFAULT_PROJECTION_ASSUMPTIONS,
      { ...y, longTermBorrowings: 1234567, hasCustomLongTermBorrowings: true }
    );
  }
  if (y.year === 2027) {
    return engine.deriveDependentFinancials(
      y,
      baseline.allInputs[idx - 1],
      engine.DEFAULT_PROJECTION_ASSUMPTIONS,
      { ...y, longTermBorrowings: 0, hasCustomLongTermBorrowings: true }
    );
  }
  return y;
});
const ltFa = engine.calculateScheduleOfFixedAssets(ltModifiedInputs);
const ltInc = engine.calculateIncomeStatement(ltModifiedInputs, ltFa);
const ltCf = engine.calculateCashFlowStatement(ltModifiedInputs, ltInc, ltFa);
const ltEq = engine.calculateEquityStatement(ltModifiedInputs, ltInc);
const ltBs = engine.calculateBalanceSheet(ltModifiedInputs, ltEq, ltFa, ltCf, undefined, ltInc);
const ltProj = engine.buildProjectedFormatData(ltModifiedInputs, ltInc, ltBs, ltCf, ltEq, ltFa);
const ltNotes = engine.generateNotesToFinancialStatements(decProfile, ltModifiedInputs.map(y => y.year), ltInc, ltBs, ltCf, ltFa);
const ltQuantNotes = engine.buildProjectedQuantNoteRows(ltProj);
assert.equal(ltBs.find(b => b.year === 2024)!.longTermBorrowings, 1234567, 'Historical 2024 Long-Term Borrowings must reflect custom user input');
const lt2027Bs = ltBs.find(b => b.year === 2027)!;
assert.equal(lt2027Bs.longTermBorrowings, 3884, 'Projected 2027 Long-Term Borrowings must equal 0 input + 3884 reclassified non-current liability');
assert.equal(lt2027Bs.totalNonCurrentLiabilities, 3884, 'Projected 2027 Total Non-Current Liabilities must remain unchanged (3884)');
assert.equal(ltProj.find(p => p.year === 2027)!.longTermLoan, 3884, 'Projected Format 2027 longTermLoan must match reclassified BS LT Borrowings (3884)');
const ltNote7Idx = ltProj.findIndex(p => p.year === 2027);
assert.equal(ltQuantNotes.find(r => r.noteNo === '7.00')!.values[ltNote7Idx], 3884, 'Projected Quant Note 7.00 must match reclassified LT borrowings');
ltBs.forEach(b => assert(Math.abs(b.balanceCheck) < 0.05, `LT-edited BS unbalanced in ${b.year}: ${b.balanceCheck}`));
ltCf.forEach(c => assert.equal(c.reconciliationStatus, 'RECONCILED', `LT-edited CF unreconciled in ${c.year}`));
assert(ltNotes.length > 0, 'Notes generation succeeded after LT borrowings edit');

// (C) New Case Clean Reset Integrity (zeroed financial data + empty company profile)
const cleanProfile = engine.createCleanCaseCompanyProfile('June 30');
const cleanHist = engine.createZeroHistoricalInputs([2023, 2024, 2025]);
const cleanProj = engine.generateProjectedYears(cleanHist[cleanHist.length - 1], engine.DEFAULT_PROJECTION_ASSUMPTIONS);
const cleanAll = [...cleanHist, ...cleanProj];
cleanAll.forEach(y => {
  assert.equal(y.salesRevenue, 0, `New Case year ${y.year} salesRevenue must start at 0`);
  assert.equal(y.longTermBorrowings, 0, `New Case year ${y.year} longTermBorrowings must start at 0`);
});
const cFa = engine.calculateScheduleOfFixedAssets(cleanAll);
const cInc = engine.calculateIncomeStatement(cleanAll, cFa);
const cCf = engine.calculateCashFlowStatement(cleanAll, cInc, cFa);
const cEq = engine.calculateEquityStatement(cleanAll, cInc);
const cBs = engine.calculateBalanceSheet(cleanAll, cEq, cFa, cCf, undefined, cInc);
const cNotes = engine.generateNotesToFinancialStatements(cleanProfile, cleanAll.map(y => y.year), cInc, cBs, cCf, cFa);
const cPrev = engine.buildPreviousFormatData(cleanAll, cInc, cBs, cCf, cEq, cFa, undefined, cleanProfile.financialYearEnd);
const cProjFmt = engine.buildProjectedFormatData(cleanAll, cInc, cBs, cCf, cEq, cFa);
cBs.forEach(b => assert(Math.abs(b.balanceCheck) < 0.05, `New Case BS unbalanced in ${b.year}: ${b.balanceCheck}`));
cCf.forEach(c => assert.equal(c.reconciliationStatus, 'RECONCILED', `New Case CF unreconciled in ${c.year}`));

capturedWorkbooks.length = 0;
exportsMod.exportCompletePackageExcel(cleanProfile, cInc, cBs, cCf, cEq, cFa, cNotes);
exportsMod.exportPreviousFinancialsExcel(cleanProfile, cPrev.slice(0, 2), cNotes);
exportsMod.exportProjectedFinancialsExcel(cleanProfile, cProjFmt);
for (const { filename, wb } of capturedWorkbooks) {
  assert(!filename.startsWith('_'), `Empty companyName export filename "${filename}" must use clean fallback prefix`);
  validateFormulaCells(wb);
}

// ============================================================================
// 6. UPLOADED REPAYMENT SCHEDULE AUTOMATION, HISTORICAL INABILITY VS PROJECTED CAPACITY, & UNEVEN RATIOS (>= 1.2pp)
// ============================================================================

// (A) Verify Historical INITIAL_HISTORICAL_INPUTS & Computed Previous Format have uneven YoY spreads >= 1.2pp
const histAsc = [...engine.INITIAL_HISTORICAL_INPUTS].sort((a, b) => a.year - b.year);
const histPrev = engine.buildPreviousFormatData(
  histAsc,
  baseline.inc.filter(i => !i.isProjected),
  baseline.bs.filter(b => !b.isProjected),
  baseline.cf.filter(c => !c.isProjected),
  baseline.eq.filter(e => !e.isProjected),
  baseline.fa.filter(f => !f.isProjected)
).sort((a, b) => a.year - b.year);

const pctDelta = (curr: number, prev: number) => ((curr - prev) / Math.max(1, Math.abs(prev))) * 100;
const histSpreadPairs: [string, number, number][] = [
  ['salesRevenue', pctDelta(histAsc[1].salesRevenue, histAsc[0].salesRevenue), pctDelta(histAsc[2].salesRevenue, histAsc[1].salesRevenue)],
  ['costOfSales', pctDelta(histAsc[1].costOfSales, histAsc[0].costOfSales), pctDelta(histAsc[2].costOfSales, histAsc[1].costOfSales)],
  ['operatingExpenses', pctDelta(histAsc[1].operatingExpenses, histAsc[0].operatingExpenses), pctDelta(histAsc[2].operatingExpenses, histAsc[1].operatingExpenses)],
  ['closingInventory', pctDelta(histAsc[1].closingInventory, histAsc[0].closingInventory), pctDelta(histAsc[2].closingInventory, histAsc[1].closingInventory)],
  ['tradeReceivables', pctDelta(histAsc[1].tradeReceivables, histAsc[0].tradeReceivables), pctDelta(histAsc[2].tradeReceivables, histAsc[1].tradeReceivables)],
  ['salaryAndAllowances', pctDelta(histPrev[1].salaryAndAllowances, histPrev[0].salaryAndAllowances), pctDelta(histPrev[2].salaryAndAllowances, histPrev[1].salaryAndAllowances)],
  ['electricCharges', pctDelta(histPrev[1].electricCharges, histPrev[0].electricCharges), pctDelta(histPrev[2].electricCharges, histPrev[1].electricCharges)],
];
for (const [label, g1, g2] of histSpreadPairs) {
  assert(
    Math.abs(g1 - g2) >= 1.2,
    `Historical YoY spread for ${label} must be >= 1.2pp (got ${g1.toFixed(2)}% vs ${g2.toFixed(2)}%)`
  );
}

// Verify Custom Element Uneven Ratio Series produces >= 1.2pp consecutive spreads
const customUnevenSeries = engine.generateCustomElementUnevenSeries(
  350000,
  [2023, 2024, 2025, 2026, 2027, 2028],
  2023,
  8.0,
  'Sukuk Profit Reserve'
);
const customYears = [2023, 2024, 2025, 2026, 2027, 2028];
for (let i = 2; i < customYears.length; i++) {
  const gPrev = pctDelta(customUnevenSeries[customYears[i - 1]], customUnevenSeries[customYears[i - 2]]);
  const gCurr = pctDelta(customUnevenSeries[customYears[i]], customUnevenSeries[customYears[i - 1]]);
  assert(
    Math.abs(gCurr - gPrev) >= 1.2,
    `Custom element uneven series spread in ${customYears[i]} must be >= 1.2pp (got ${gPrev.toFixed(2)}% vs ${gCurr.toFixed(2)}%)`
  );
}

// (B) Automated Schedule Generation, Running Balance Auto-Calc, and Recalculation
const {
  generateStandardRepaymentSchedule,
  recalculateRepaymentSchedule,
  getAttachedReferenceRepaymentSchedule,
} = await import('./src/services/repaymentScheduleParser');

const genSched = generateStandardRepaymentSchedule({
  investmentMade: 2500000,
  annualProfitRatePct: 14.5,
  numberOfInstallments: 48,
  interval: 'Monthly',
  disbursementDateRaw: '01/01/2026',
  firstInstallmentDateRaw: '01/01/2026',
  financialYearEnd: '31 December',
  selectedModelYears: [2023, 2024, 2025, 2026, 2027, 2028, 2029],
});
assert(genSched.isValid, 'Generated standard repayment schedule must be valid');
assert.equal(genSched.closingBalance, 0, 'Generated schedule closingBalance must amortize cleanly to 0');
assert(Math.abs(genSched.grandTotalPrincipal - 2500000) < 0.05, 'Generated grandTotalPrincipal must equal Investment Made');

// Inline edit row 1 principal + gestation and confirm recalculateRepaymentSchedule updates running balance and totals
const editedSched = recalculateRepaymentSchedule(
  {
    ...genSched,
    rows: genSched.rows.map((r, idx) =>
      idx === 1 ? { ...r, instPrincipal: r.instPrincipal + 1000, gestationPayment: 500 } : r
    ),
  },
  '31 December',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029]
);
assert.equal(editedSched.grandTotalGestationPayment, 500, 'Recalculated schedule must aggregate Gestation Payment');
assert(Math.abs(editedSched.grandTotalDebtService - (editedSched.grandTotalPrincipal + editedSched.grandTotalProfit + 500)) < 0.05, 'Grand total debt service must include gestation payments');
assert(Math.abs(editedSched.rows[1].balance - (2500000 - editedSched.rows[1].instPrincipal)) < 0.05, 'Recalculated row 1 balance must reflect edited principal');

// (C) Client ABABIL Schedule Implementation: Historical Pre-Rescheduling Inability (< 1.0x DSCR) vs Projected Servicing Sufficiency (>= 1.25x DSCR)
const ababilSched = getAttachedReferenceRepaymentSchedule('31 December', [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032]);
assert.equal(ababilSched.closingBalance, 0, 'ABABIL schedule closingBalance must be 0');
assert.equal(ababilSched.metadata.gestationPeriod, '0 Days');
assert.equal(ababilSched.metadata.lastInstallmentMinimized, 'No');

const ababilHistStore = Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(i => [i.year, i]));
const ababilResult = engine.implementRepaymentScheduleIntoModel({
  schedule: ababilSched,
  historicalYearsStore: ababilHistStore,
  customProjectedOverrides: {},
  assumptions: engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const ababilOrdered = [
  ...(ababilResult.assumptions.selectedHistoricalYears || []).map(y => ababilResult.historicalYearsStore[y]),
  ...(ababilResult.assumptions.selectedProjectedYears || []).map(y => ababilResult.customProjectedOverrides[y]),
].sort((a, b) => a.year - b.year);

const abFa = engine.calculateScheduleOfFixedAssets(ababilOrdered);
const abInc = engine.calculateIncomeStatement(ababilOrdered, abFa);
const abCf = engine.calculateCashFlowStatement(ababilOrdered, abInc, abFa);
const abEq = engine.calculateEquityStatement(ababilOrdered, abInc);
const abBs = engine.calculateBalanceSheet(ababilOrdered, abEq, abFa, abCf, undefined, abInc);
const abDscr = engine.calculateDebtServiceCoverage(ababilOrdered, abInc, abBs, abCf);
const abProj = engine.buildProjectedFormatData(ababilOrdered, abInc, abBs, abCf, abEq, abFa);

abBs.forEach(b => assert(Math.abs(b.balanceCheck) < 0.05, `ABABIL BS unbalanced in ${b.year}: ${b.balanceCheck}`));
abCf.forEach(c => assert.equal(c.reconciliationStatus, 'RECONCILED', `ABABIL CF not reconciled in ${c.year}`));

const histAbDscr = abDscr.filter(d => !d.isProjected);
const projSchedAbDscr = abDscr.filter(d => d.isProjected && d.isScheduleCovered);
assert(histAbDscr.length >= 3 && projSchedAbDscr.length >= 5, 'ABABIL model must cover both historical and scheduled projected years');
histAbDscr.forEach(h => {
  assert(h.ebitdaDscr < 1.0, `Historical ${h.year} EBITDA DSCR must show inability (< 1.0x) to justify rescheduling, got ${h.ebitdaDscr}`);
  assert.equal(h.capacityStatus, 'DEFICIT', `Historical ${h.year} capacityStatus must be DEFICIT`);
  assert((h.reschedulingContext || '').length > 10, `Historical ${h.year} missing reschedulingContext`);
});
projSchedAbDscr.forEach(p => {
  assert(p.ebitdaDscr >= 1.25, `Projected scheduled ${p.year} EBITDA DSCR must be >= 1.25x, got ${p.ebitdaDscr}`);
  assert(p.cashDscr >= 1.15, `Projected scheduled ${p.year} Cash DSCR must be >= 1.15x, got ${p.cashDscr}`);
  assert(p.closingCash > 0, `Projected scheduled ${p.year} Closing Cash must be positive, got ${p.closingCash}`);
  assert(p.capacityStatus === 'STRONG' || p.capacityStatus === 'ADEQUATE', `Projected scheduled ${p.year} status must be STRONG/ADEQUATE`);
});

// (D) Export Workbooks containing 9-Column Repayment Schedule & DSCR Justification pass formula validation
const abNotes = engine.generateNotesToFinancialStatements(
  engine.INITIAL_COMPANY_PROFILE,
  ababilOrdered.map(y => y.year),
  abInc,
  abBs,
  abCf,
  abFa
);
capturedWorkbooks.length = 0;
exportsMod.exportRepaymentScheduleExcel(engine.INITIAL_COMPANY_PROFILE, ababilSched, abDscr);
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abInc,
  abBs,
  abCf,
  abEq,
  abFa,
  abNotes,
  'ababil_complete_with_schedule.xlsx',
  abDscr,
  undefined,
  ababilSched
);
exportsMod.exportProjectedFinancialsExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abProj,
  undefined,
  undefined,
  ababilSched,
  abDscr
);
assert.equal(capturedWorkbooks.length, 3, 'Expected 3 schedule-integrated Excel exports');
for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  const hasScheduleSheet = wb.SheetNames.some(s => s.includes('Repayment Schedule'));
  assert(hasScheduleSheet, `Export ${filename} must include Repayment Schedule worksheet`);
}

// ============================================================================
// 9. CHARTERED ACCOUNTANCY LOAN RESCHEDULING, AUDIT ENGINE & PDF-PARITY EXPORTS
// ============================================================================

// (A) Editable Loan Interest Rate (15.50% default + cascading recalculation)
assert.equal(
  engine.DEFAULT_PROJECTION_ASSUMPTIONS.loanInterestRatePct,
  15.5,
  'Default loanInterestRatePct must be 15.50%'
);

const rateSampleIdx = baseline.allInputs.findIndex(y => y.year === 2024);
const rateLowYear = engine.recalculateYearOnLoanOrRateChange(
  baseline.allInputs[rateSampleIdx],
  baseline.allInputs[rateSampleIdx - 1],
  { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, loanInterestRatePct: 12.5 },
  { loanRateOverridePct: 12.5, recalculateFinanceCostFromDebt: true }
);
const rateHighYear = engine.recalculateYearOnLoanOrRateChange(
  baseline.allInputs[rateSampleIdx],
  baseline.allInputs[rateSampleIdx - 1],
  { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, loanInterestRatePct: 18.0 },
  { loanRateOverridePct: 18.0, recalculateFinanceCostFromDebt: true }
);
assert(
  rateHighYear.financeCost > rateLowYear.financeCost,
  `Higher loan interest rate (18%) must increase Finance Cost (${rateHighYear.financeCost}) vs 12.5% (${rateLowYear.financeCost})`
);
assert.equal(
  rateHighYear.operatingExpenses,
  rateLowYear.operatingExpenses,
  'Operating Expenses must remain preserved when loan interest rate changes'
);

const rateHighInputs = baseline.allInputs.map((y, idx) =>
  idx === rateSampleIdx ? rateHighYear : y
);
const rateFa = engine.calculateScheduleOfFixedAssets(rateHighInputs);
const rateInc = engine.calculateIncomeStatement(rateHighInputs, rateFa);
const rateCf = engine.calculateCashFlowStatement(rateHighInputs, rateInc, rateFa);
const rateEq = engine.calculateEquityStatement(rateHighInputs, rateInc);
const rateBs = engine.calculateBalanceSheet(rateHighInputs, rateEq, rateFa, rateCf, undefined, rateInc);
rateBs.forEach(b =>
  assert(Math.abs(b.balanceCheck) < 0.05, `Loan-rate-recalculated BS unbalanced in ${b.year}: ${b.balanceCheck}`)
);
rateCf.forEach(c =>
  assert.equal(c.reconciliationStatus, 'RECONCILED', `Loan-rate-recalculated CF unreconciled in ${c.year}`)
);

// (B) Editable Historical & Projected Short-Term + Long-Term Borrowings Propagation
const debtModifiedInputs = baseline.allInputs.map((y, idx) => {
  if (y.year === 2024) {
    return engine.deriveDependentFinancials(
      y,
      idx > 0 ? baseline.allInputs[idx - 1] : null,
      engine.DEFAULT_PROJECTION_ASSUMPTIONS,
      {
        ...y,
        shortTermBorrowings: 456789,
        hasCustomShortTermBorrowings: true,
        longTermBorrowings: 2345678,
        hasCustomLongTermBorrowings: true,
      }
    );
  }
  if (y.year === 2027) {
    return engine.deriveDependentFinancials(
      y,
      baseline.allInputs[idx - 1],
      engine.DEFAULT_PROJECTION_ASSUMPTIONS,
      {
        ...y,
        shortTermBorrowings: 321000,
        hasCustomShortTermBorrowings: true,
        longTermBorrowings: 1650000,
        hasCustomLongTermBorrowings: true,
      }
    );
  }
  return y;
});
const dmFa = engine.calculateScheduleOfFixedAssets(debtModifiedInputs);
const dmInc = engine.calculateIncomeStatement(debtModifiedInputs, dmFa);
const dmCf = engine.calculateCashFlowStatement(debtModifiedInputs, dmInc, dmFa);
const dmEq = engine.calculateEquityStatement(debtModifiedInputs, dmInc);
const dmBs = engine.calculateBalanceSheet(debtModifiedInputs, dmEq, dmFa, dmCf, undefined, dmInc);
const dmProj = engine.buildProjectedFormatData(debtModifiedInputs, dmInc, dmBs, dmCf, dmEq, dmFa);
const dmQuantNotes = engine.buildProjectedQuantNoteRows(dmProj);

assert.equal(dmBs.find(b => b.year === 2024)!.shortTermBorrowings, 456789, '2024 Short-Term Borrowings must match custom edit');
assert.equal(dmBs.find(b => b.year === 2024)!.longTermBorrowings, 2345678, '2024 Long-Term Borrowings must match custom edit');
assert.equal(dmProj.find(p => p.year === 2027)!.shortTermLoan, 321000, 'Projected 2027 shortTermLoan must match custom edit');
assert.equal(dmProj.find(p => p.year === 2027)!.longTermLoan, 1650000, 'Projected 2027 longTermLoan must match custom edit');
const idx2027Proj = dmProj.findIndex(p => p.year === 2027);
assert.equal(dmQuantNotes.find(r => r.noteNo === '7.00')!.values[idx2027Proj], 1650000, 'Quant Note 7.00 must reflect edited LT loan');
assert.equal(
  dmQuantNotes.find(r => r.configId === 'bs_shortTermBorrowings' && !r.isSectionHeader)!.values[idx2027Proj],
  321000,
  'Quant Note 10.00 Bank Loan row must reflect edited ST loan'
);
dmBs.forEach(b => assert(Math.abs(b.balanceCheck) < 0.05, `ST+LT-edited BS unbalanced in ${b.year}: ${b.balanceCheck}`));
dmCf.forEach(c => assert.equal(c.reconciliationStatus, 'RECONCILED', `ST+LT-edited CF unreconciled in ${c.year}`));

// (C) Exclusive statementConfig Calculation (deselecting cf_finance_paid & inc_interestIncome keeps BS balanced; deselecting bs_otherCurrentAssets zeros it cleanly)
const exclusiveIncCfConfig: StatementConfigItem[] = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item =>
  item.id === 'cf_finance_paid' || item.id === 'inc_interestIncome'
    ? { ...item, isVisible: false }
    : item
);
const exclIncCfRes = runPipeline(exclusiveIncCfConfig);
exclIncCfRes.inc.forEach(i => {
  assert.equal(i.interestIncome, 0, `Deselected inc_interestIncome must be 0 in ${i.year}`);
});
exclIncCfRes.bs.forEach(b => {
  assert(Math.abs(b.balanceCheck) < 0.05, `Exclusive Inc/CF-config BS unbalanced in ${b.year}: ${b.balanceCheck}`);
});
exclIncCfRes.cf.forEach(c => {
  assert.equal(c.financeCostPaid, 0, `Deselected cf_finance_paid must be 0 in ${c.year}`);
  if (c.year === 2023) {
    assert.equal(c.reconciliationStatus, 'VARIANCE_IDENTIFIED', 'Year 1 CF must transparently flag variance when CF line hidden');
  } else {
    assert.equal(c.reconciliationStatus, 'RECONCILED', `Exclusive Inc/CF-config CF unreconciled in ${c.year}`);
  }
});

const exclusiveBsConfig: StatementConfigItem[] = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item =>
  item.id === 'bs_otherCurrentAssets' ? { ...item, isVisible: false } : item
);
const exclBsRes = runPipeline(exclusiveBsConfig);
exclBsRes.bs.forEach((b, idx) => {
  const baseOtherCA = baseline.bs[idx].otherCurrentAssets;
  assert.equal(b.otherCurrentAssets, 0, `Deselected bs_otherCurrentAssets must be 0 in ${b.year}`);
  assert(
    Math.abs(b.balanceCheck + baseOtherCA) < 0.05,
    `Deselecting bs_otherCurrentAssets in ${b.year} must reflect exact hidden difference (-${baseOtherCA}), got ${b.balanceCheck}`
  );
});
exclBsRes.cf.forEach(c => {
  if (c.year === 2023) {
    assert.equal(c.reconciliationStatus, 'VARIANCE_IDENTIFIED', 'Year 1 CF must transparently flag variance when BS working capital line hidden');
  } else {
    assert.equal(c.reconciliationStatus, 'RECONCILED', `Exclusive BS-config CF unreconciled in ${c.year}`);
  }
});

// (D) Chartered Accountancy Audit & Instant Rectification Engine
const auditMod = await import('./src/services/charteredAuditEngine');
const cleanAbabilAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: ababilOrdered,
  incomeStatements: abInc,
  balanceSheets: abBs,
  cashFlowStatements: abCf,
  equityStatements: abEq,
  fixedAssetsSchedule: abFa,
  debtServiceCoverage: abDscr,
  assumptions: ababilResult.assumptions,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert.equal(
  cleanAbabilAudit.criticalCount,
  0,
  `Integrated ABABIL baseline must have 0 critical audit errors (found ${cleanAbabilAudit.criticalCount}: ${cleanAbabilAudit.findings.filter(f => f.severity === 'critical').map(f => f.title).join('; ')})`
);

// Inject synthetic errors: BS override variance + CF cash mismatch + Year 1 new loan proceeds
const brokenInputs = ababilOrdered.map((y, idx) => {
  if (idx === 3 && y.isProjected) {
    return {
      ...y,
      financingProceedsBorrowings: 500000,
      cashFlowFromFinancing: (y.cashFlowFromFinancing || 0) + 500000,
    };
  }
  return y;
});
const brokenOverrides: StatementCellOverrides = {
  bs_tradeReceivables: { 2024: abBs.find(b => b.year === 2024)!.tradeReceivables + 95000 },
  bs_cashAndEquivalents: { 2025: abBs.find(b => b.year === 2025)!.cashAndEquivalents + 42000 },
};
const brokenOpts = { statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS, cellOverrides: brokenOverrides };
const brFa = engine.calculateScheduleOfFixedAssets(brokenInputs, brokenOpts);
const brInc = engine.calculateIncomeStatement(brokenInputs, brFa, brokenOpts);
const brCf = engine.calculateCashFlowStatement(brokenInputs, brInc, brFa, brokenOpts);
const brEq = engine.calculateEquityStatement(brokenInputs, brInc, brokenOpts);
const brBs = engine.calculateBalanceSheet(brokenInputs, brEq, brFa, brCf, brokenOpts, brInc);
const brDscr = engine.calculateDebtServiceCoverage(brokenInputs, brInc, brBs, brCf, ababilSched, brokenOpts);

const preRectAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: brokenInputs,
  incomeStatements: brInc,
  balanceSheets: brBs,
  cashFlowStatements: brCf,
  equityStatements: brEq,
  fixedAssetsSchedule: brFa,
  debtServiceCoverage: brDscr,
  assumptions: ababilResult.assumptions,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  cellOverrides: brokenOverrides,
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert(preRectAudit.criticalCount > 0, 'Audit must detect injected BS/CF critical discrepancies');
assert(preRectAudit.autoRectifiableCount > 0, 'Audit must classify injected discrepancies as auto-rectifiable');

const rectified = auditMod.applyInstantAuditRectifications({
  allYearsInputs: brokenInputs,
  historicalYearsStore: Object.fromEntries(brokenInputs.filter(y => !y.isProjected).map(y => [y.year, y])),
  customProjectedOverrides: Object.fromEntries(brokenInputs.filter(y => y.isProjected).map(y => [y.year, y])),
  assumptions: ababilResult.assumptions,
  cellOverrides: brokenOverrides,
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert(rectified.appliedFindingIds.length > 0, 'Instant Rectification must apply fixes');
assert.equal(
  rectified.postAuditReport.criticalCount,
  0,
  `Post-rectification criticalCount must drop to 0 (got ${rectified.postAuditReport.criticalCount}: ${rectified.postAuditReport.findings.filter(f => f.severity === 'critical').map(f => `${f.id}:${f.title}`).join('; ')})`
);
assert.equal(
  rectified.postAuditReport.autoRectifiableCount,
  0,
  `Post-rectification autoRectifiableCount must drop to 0 (got ${rectified.postAuditReport.autoRectifiableCount}: ${rectified.postAuditReport.findings.filter(f => f.isAutoRectifiable).map(f => `${f.id}:${f.title}`).join('; ')})`
);

// (E) PDF-Parity Excel Styling, Print Setup, Real Styled .xlsx Binary Write & Word .docx Exports
const xlsxStyleMod = require('xlsx-js-style') as {
  write: (wb: XlsxType.WorkBook, opts: { type: 'buffer'; bookType: 'xlsx' }) => Buffer;
};

capturedWorkbooks.length = 0;
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abInc,
  abBs,
  abCf,
  abEq,
  abFa,
  abNotes,
  'parity_complete.xlsx',
  abDscr,
  undefined,
  ababilSched
);
exportsMod.exportPreviousFinancialsExcel(
  engine.INITIAL_COMPANY_PROFILE,
  baseline.prev.slice(0, 2),
  baseline.notes
);
exportsMod.exportProjectedFinancialsExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abProj,
  undefined,
  undefined,
  ababilSched,
  abDscr
);
exportsMod.exportRepaymentScheduleExcel(engine.INITIAL_COMPANY_PROFILE, ababilSched, abDscr);

assert.equal(capturedWorkbooks.length, 4, 'Expected 4 parity Excel workbooks captured');
for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  const binBuf = xlsxStyleMod.write(wb, { type: 'buffer', bookType: 'xlsx' });
  assert(Buffer.isBuffer(binBuf) && binBuf.length > 5000, `Styled .xlsx binary export failed/too small for ${filename}`);

  // Every worksheet must carry A4 pageSetup & margins matching PDF layout
  for (const sName of wb.SheetNames) {
    const ws = wb.Sheets[sName] as any;
    assert.equal(ws['!pageSetup']?.paperSize, 9, `${filename}!${sName} must target A4 paperSize (9)`);
    assert(ws['!margins'] && typeof ws['!margins'].top === 'number', `${filename}!${sName} must declare !margins`);
  }
}

// Verify Section 76 Cover sheet, Helvetica font & navy banner fill
const compWb = capturedWorkbooks[0].wb;
assert(compWb.SheetNames[0].includes('Cover'), `Section 76 workbook must start with Cover sheet, got ${compWb.SheetNames[0]}`);
const incWs = compWb.Sheets['1. Income Statement'] as any;
assert(
  String(incWs['A1']?.s?.fill?.fgColor?.rgb || '').toUpperCase().endsWith('0F172A'),
  `Section 76 banner row must have PDF navy fill #0F172A, got ${incWs['A1']?.s?.fill?.fgColor?.rgb}`
);
assert.equal(incWs['A1']?.s?.font?.name, 'Helvetica', 'Section 76 must use Helvetica font matching PDF');

// Verify Previous Format uses Times New Roman matching PDF
const prevWb = capturedWorkbooks[1].wb;
const prevBsWs = prevWb.Sheets['1. Financial Position'] as any;
assert.equal(prevBsWs['A1']?.s?.font?.name, 'Times New Roman', 'Previous Format must use Times New Roman matching PDF');

// Verify Projected Format Landscape A4 + Schedule-A multi-row Cost merge
const projWb = capturedWorkbooks[2].wb;
const projBsWs = projWb.Sheets['1. Financial Position'] as any;
assert.equal(projBsWs['!pageSetup']?.orientation, 'landscape', 'Projected Format BS must use Landscape orientation matching PDF');
assert.equal(projBsWs['A1']?.s?.font?.name, 'Helvetica', 'Projected Format must use Helvetica matching PDF');
const projSchedAWs = projWb.Sheets['5. Schedule-A PPE'] as any;
assert(
  (projSchedAWs['!merges'] || []).some((m: XlsxType.Range) => m.s.c === 2 && m.e.c === 5),
  'Projected Schedule A must include merged Cost group header spanning C..F'
);

// Verify all 4 Word (.docx) PDF-parity exports generate real binary .docx documents cleanly
exportsMod.clearCapturedDocxExportsForTest();
await exportsMod.exportCompletePackageWord(
  engine.INITIAL_COMPANY_PROFILE,
  abInc,
  abBs,
  abCf,
  abEq,
  abFa,
  abNotes,
  'parity_complete.docx',
  abDscr,
  undefined,
  ababilSched
);
await exportsMod.exportPreviousFinancialsWord(
  engine.INITIAL_COMPANY_PROFILE,
  baseline.prev.slice(0, 2),
  baseline.notes
);
await exportsMod.exportProjectedFinancialsWord(
  engine.INITIAL_COMPANY_PROFILE,
  abProj,
  undefined,
  undefined,
  ababilSched,
  abDscr
);
await exportsMod.exportRepaymentScheduleWord(engine.INITIAL_COMPANY_PROFILE, ababilSched, abDscr);

const capturedDocx = exportsMod.getCapturedDocxExportsForTest();
assert.equal(capturedDocx.length, 4, `Expected 4 captured Word .docx exports, got ${capturedDocx.length}`);
for (const docItem of capturedDocx) {
  assert(docItem.size > 5000, `Word .docx export ${docItem.filename} produced suspiciously small buffer (${docItem.size} bytes)`);
}

xlsxCjs.writeFile = origWriteFile;

// ============================================================================
// 10. SAVED USER DEFAULT CONFIG, HISTORICAL UNPAID LOANS & FINAL YEAR LT = NIL
// ============================================================================

// (A) Save User-Selected Financial Statement Items as Default (mock globalThis.localStorage)
const memStorage: Record<string, string> = {};
(globalThis as unknown as { localStorage: Storage }).localStorage = {
  getItem: (k: string) => (k in memStorage ? memStorage[k] : null),
  setItem: (k: string, v: string) => {
    memStorage[k] = String(v);
  },
  removeItem: (k: string) => {
    delete memStorage[k];
  },
  clear: () => {
    Object.keys(memStorage).forEach(k => delete memStorage[k]);
  },
  key: (i: number) => Object.keys(memStorage)[i] ?? null,
  get length() {
    return Object.keys(memStorage).length;
  },
} as Storage;

const customSavedCfg: StatementConfigItem[] = engine.DEFAULT_STATEMENT_CONFIG_ITEMS.map(item =>
  item.id === 'bs_otherNonCurrentAssets'
    ? { ...item, isVisible: false }
    : item.id === 'inc_revenue'
    ? { ...item, label: 'Turnover & Net Sales' }
    : item
).concat([
  {
    id: 'custom_test_default_line',
    statement: 'income',
    section: 'Operating Expenses',
    label: 'Saved Custom Audit Fee',
    isMandatory: false,
    isVisible: true,
    order: 99,
    isCustom: true,
    sign: 'negative',
    customValues: { 2025: 12345 },
  },
]);

const savedRes = engine.saveStatementConfigAsDefault(customSavedCfg);
assert.equal(savedRes.ok, true, 'saveStatementConfigAsDefault must succeed when storage is available');

const reloadedCfg = engine.loadDefaultStatementConfig();
assert.equal(reloadedCfg.hasSavedDefault, true, 'loadDefaultStatementConfig must report hasSavedDefault=true');
assert.equal(
  reloadedCfg.items.find(i => i.id === 'bs_otherNonCurrentAssets')!.isVisible,
  false,
  'Deselected item must persist across reloads'
);
assert.equal(
  reloadedCfg.items.find(i => i.id === 'inc_revenue')!.label,
  'Turnover & Net Sales',
  'Customized label must persist across reloads'
);
const reloadedCustom = reloadedCfg.items.find(i => i.id === 'custom_test_default_line');
assert(reloadedCustom, 'Saved custom element template must persist across reloads');
assert.deepEqual(reloadedCustom!.customValues, {}, 'Saved default template must clear case-specific customValues');

const factoryRestored = engine.clearSavedDefaultStatementConfig();
assert.equal(
  factoryRestored.find(i => i.id === 'bs_otherNonCurrentAssets')!.isVisible,
  true,
  'clearSavedDefaultStatementConfig must restore factory defaults'
);
assert.equal(engine.loadDefaultStatementConfig().hasSavedDefault, false, 'Cleared default must report hasSavedDefault=false');

// (B) Recognition of Previous Unpaid Loans under Long-Term Borrowings & Finance Cost (ABABIL schedule)
const abHist2023 = ababilOrdered.find(y => y.year === 2023)!;
const abHist2024 = ababilOrdered.find(y => y.year === 2024)!;
const abHist2025 = ababilOrdered.find(y => y.year === 2025)!;
[abHist2023, abHist2024, abHist2025].forEach(h => {
  assert.equal(h.repaymentOfBorrowings, 0, `Unpaid historical year ${h.year} must carry 0 principal repayment`);
  assert.equal(h.financingProceedsBorrowings, 0, `Unpaid historical year ${h.year} must carry 0 new borrowing proceeds`);
  assert.equal(h.shortTermBorrowings, 0, `Unpaid historical year ${h.year} must recognize loan under Long-Term Borrowings (ST=0)`);
  assert(h.longTermBorrowings > 0, `Unpaid historical year ${h.year} must carry positive Long-Term Borrowings`);
  assert(h.financeCost > 0, `Unpaid historical year ${h.year} must recognize Finance Cost on unpaid debt`);
});
assert(
  Math.abs(abHist2025.longTermBorrowings - ababilSched.metadata.investmentMade) < 0.05,
  `2025 Long-Term Borrowings (${abHist2025.longTermBorrowings}) must match unpaid loan balance (${ababilSched.metadata.investmentMade})`
);

// (C) Avoidance of 2027 Disbursement Double-Counting & Complete LT Settlement to NIL (0) by Final Projected Year
const ab2027 = ababilOrdered.find(y => y.year === 2027)!;
const abFinal = ababilOrdered[ababilOrdered.length - 1];
assert(
  Math.abs(ab2027.longTermBorrowings - 2113842.29) < 1,
  `Projected 2027 LT Borrowings must equal schedule closing balance 2113842.29 (no double counting), got ${ab2027.longTermBorrowings}`
);
assert.equal(
  abFinal.longTermBorrowings,
  0,
  `Final projected year (${abFinal.year}) Long-Term Borrowings must be NIL (0), got ${abFinal.longTermBorrowings}`
);
assert.equal(
  abBs[abBs.length - 1].longTermBorrowings,
  0,
  `Final projected Balance Sheet (${abFinal.year}) Long-Term Borrowings must be NIL (0)`
);
assert(
  cleanAbabilAudit.passedChecks.some(p => p.id === 'pass-final-lt-nil'),
  'Audit report must verify pass-final-lt-nil passed check when final projected LT debt is 0'
);

// (D) Shorter 7-Year Horizon Ending 2032 Also Settles LT Borrowings to NIL (0)
const shortHorizonRes = engine.implementRepaymentScheduleIntoModel({
  schedule: ababilSched,
  historicalYearsStore: ababilHistStore,
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028, 2029, 2030, 2031, 2032],
    projectedYearsCount: 7,
  },
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const shortHorizonFinal =
  shortHorizonRes.customProjectedOverrides[
    shortHorizonRes.assumptions.selectedProjectedYears![
      shortHorizonRes.assumptions.selectedProjectedYears!.length - 1
    ]
  ];
assert.equal(
  shortHorizonFinal.longTermBorrowings,
  0,
  `Schedule terminal year (${shortHorizonFinal.year}) Long-Term Borrowings must be NIL (0), got ${shortHorizonFinal.longTermBorrowings}`
);

// (E) Automatic Projection Horizon (Without Uploaded Schedule) Also Settles Long-Term Borrowings to NIL (0) by Final Projected Year
const baselineFinalBs = baseline.bs[baseline.bs.length - 1];
assert.equal(
  baselineFinalBs.longTermBorrowings,
  0,
  `Baseline automatic projection final year (${baselineFinalBs.year}) Long-Term Borrowings must be NIL (0), got ${baselineFinalBs.longTermBorrowings}`
);

// (F) Audit Detection & Instant Rectification of Unsettled Final-Year Long-Term Borrowings
const unsettledInputs = ababilOrdered.map((y, idx) =>
  idx === ababilOrdered.length - 1
    ? { ...y, longTermBorrowings: 125000, hasCustomLongTermBorrowings: true }
    : y
);
const usFa = engine.calculateScheduleOfFixedAssets(unsettledInputs);
const usInc = engine.calculateIncomeStatement(unsettledInputs, usFa);
const usCf = engine.calculateCashFlowStatement(unsettledInputs, usInc, usFa);
const usEq = engine.calculateEquityStatement(unsettledInputs, usInc);
const usBs = engine.calculateBalanceSheet(unsettledInputs, usEq, usFa, usCf, undefined, usInc);
const usDscr = engine.calculateDebtServiceCoverage(unsettledInputs, usInc, usBs, usCf, ababilSched);
const unsettledAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: unsettledInputs,
  incomeStatements: usInc,
  balanceSheets: usBs,
  cashFlowStatements: usCf,
  equityStatements: usEq,
  fixedAssetsSchedule: usFa,
  debtServiceCoverage: usDscr,
  assumptions: ababilResult.assumptions,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert(
  unsettledAudit.findings.some(f => f.rectificationAction === 'SETTLE_FINAL_YEAR_LT_BORROWINGS'),
  'Audit engine must detect unsettled LT borrowings in final projected year under implemented schedule'
);
const settledRect = auditMod.applyInstantAuditRectifications({
  allYearsInputs: unsettledInputs,
  historicalYearsStore: Object.fromEntries(unsettledInputs.filter(y => !y.isProjected).map(y => [y.year, y])),
  customProjectedOverrides: Object.fromEntries(unsettledInputs.filter(y => y.isProjected).map(y => [y.year, y])),
  assumptions: ababilResult.assumptions,
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert.equal(settledRect.postAuditReport.criticalCount, 0, 'Instant rectification must resolve unsettled final-year LT borrowings cleanly');
assert.equal(
  settledRect.customProjectedOverrides[abFinal.year].longTermBorrowings,
  0,
  'Instant rectification must settle final projected year LT borrowings to 0'
);

// ============================================================================
// 11. PRESERVE EXISTING TEMPLATES & COMPLETE EXPORT OF USER-SELECTED ITEMS
// ============================================================================
import zlib from 'node:zlib';

function extractZipXmlText(buf: Uint8Array): string {
  const b = Buffer.from(buf);
  let out = '';
  // Find End of Central Directory (0x06054b50)
  let eocd = -1;
  for (let i = b.length - 22; i >= Math.max(0, b.length - 65558); i--) {
    if (b.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd >= 0) {
    const cdSize = b.readUInt32LE(eocd + 12);
    const cdOffset = b.readUInt32LE(eocd + 16);
    let pos = cdOffset;
    const endPos = cdOffset + cdSize;
    while (pos + 46 <= endPos && b.readUInt32LE(pos) === 0x02014b50) {
      const method = b.readUInt16LE(pos + 10);
      const compSize = b.readUInt32LE(pos + 20);
      const nameLen = b.readUInt16LE(pos + 28);
      const extraLen = b.readUInt16LE(pos + 30);
      const commentLen = b.readUInt16LE(pos + 32);
      const localOffset = b.readUInt32LE(pos + 42);
      const name = b.subarray(pos + 46, pos + 46 + nameLen).toString('utf8');
      pos += 46 + nameLen + extraLen + commentLen;
      if (name.endsWith('.xml') && localOffset + 30 <= b.length && b.readUInt32LE(localOffset) === 0x04034b50) {
        const lNameLen = b.readUInt16LE(localOffset + 26);
        const lExtraLen = b.readUInt16LE(localOffset + 28);
        const dataStart = localOffset + 30 + lNameLen + lExtraLen;
        const slice = b.subarray(dataStart, dataStart + compSize);
        const raw = method === 8 ? zlib.inflateRawSync(slice) : slice;
        out += raw.toString('utf8') + '\n';
      }
    }
  }
  return out
    .replace(/<[^>]+>/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/\s+/g, ' ');
}

const { jsPDF: JsPdfCtor } = (await import('jspdf')) as unknown as {
  jsPDF: {
    API: {
      events: unknown[];
    };
  };
};
const capturedPdfText: { filename: string; text: string }[] = [];
let pdfHookActive = true;
JsPdfCtor.API.events.push([
  'initialized',
  function (this: {
    save: (f?: string) => void;
    internal?: { pages?: Record<string, string[]> };
  }) {
    const origInstSave = this.save;
    this.save = (filename = 'doc.pdf') => {
      if (!pdfHookActive) {
        return origInstSave.call(this, filename);
      }
      const pagesObj = this.internal?.pages || {};
      const joined = Object.values(pagesObj)
        .filter(Array.isArray)
        .map(p => p.join('\n'))
        .join('\n');
      const tjText = Array.from(joined.matchAll(/\(([^()]*)\)\s*Tj/g))
        .map(m => m[1])
        .join(' ')
        .replace(/\\([()\\])/g, '$1')
        .replace(/\s+/g, ' ');
      capturedPdfText.push({ filename, text: `${joined}\n${tjText}` });
    };
  },
]);

// (A) Baseline Template Preservation: uncustomized Previous & Projected exports MUST retain exact single-line Fixed Assets tables
capturedWorkbooks.length = 0;
capturedPdfText.length = 0;
exportsMod.clearCapturedDocxExportsForTest();

exportsMod.exportPreviousFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, baseline.prev.slice(0, 2), baseline.notes);
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, baseline.proj);
await exportsMod.exportPreviousFinancialsWord(engine.INITIAL_COMPANY_PROFILE, baseline.prev.slice(0, 2), baseline.notes);
await exportsMod.exportProjectedFinancialsWord(engine.INITIAL_COMPANY_PROFILE, baseline.proj);
exportsMod.exportPreviousFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, baseline.prev.slice(0, 2), baseline.notes);
exportsMod.exportProjectedFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, baseline.proj);

assert.equal(capturedWorkbooks.length, 2, 'Expected 2 baseline format Excel workbooks');
capturedWorkbooks.forEach(({ wb }) => validateFormulaCells(wb));

const basePrevFaRows = xlsxCjs.utils.sheet_to_json<(string | number)[]>(
  capturedWorkbooks[0].wb.Sheets['5. Fixed Assets & Notes'],
  { header: 1 }
);
const basePrevFaPartic = basePrevFaRows.map(r => String(r[0] ?? ''));
assert(basePrevFaPartic.includes('Fixed Assets'), 'Uncustomized Previous FA Excel must keep single Fixed Assets row');
assert(basePrevFaPartic.includes('Taka'), 'Uncustomized Previous FA Excel must keep Taka total row');
assert(!basePrevFaPartic.includes('Land & Building'), 'Uncustomized Previous FA Excel must not expand detailed asset classes');

const baseProjSchARows = xlsxCjs.utils.sheet_to_json<(string | number)[]>(
  capturedWorkbooks[1].wb.Sheets['5. Schedule-A PPE'],
  { header: 1 }
);
const baseProjSchAPartic = baseProjSchARows.map(r => String(r[1] ?? ''));
assert(baseProjSchAPartic.includes('Property Plant & Equipment'), 'Uncustomized Projected Schedule-A Excel must keep single PPE row');
assert(baseProjSchAPartic.includes('Total'), 'Uncustomized Projected Schedule-A Excel must keep Total row');
assert(!baseProjSchAPartic.includes('Land & Building'), 'Uncustomized Projected Schedule-A Excel must not expand detailed asset classes');

const baseDocx = exportsMod.getCapturedDocxExportsForTest();
assert.equal(baseDocx.length, 2);
assert(extractZipXmlText(baseDocx[0].buffer!).includes('Fixed Assets'), 'Uncustomized Previous Word must include Fixed Assets');
assert(extractZipXmlText(baseDocx[1].buffer!).includes('Property Plant & Equipment'), 'Uncustomized Projected Word must include Property Plant & Equipment');

// (B) User-Selected Custom Financial Items (including ZERO-valued rows) Across ALL Formats (Excel, Word, PDF)
const phase2CustomItems: StatementConfigItem[] = [
  { id: 'p2_inc_rev_zero', statement: 'income', section: 'Revenue & Gross Margin', label: 'P2 Zero Service Fee', isMandatory: false, isVisible: true, order: 301, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_inc_opex_zero', statement: 'income', section: 'Operating Expenses', label: 'P2 Zero Marketing Levy', isMandatory: false, isVisible: true, order: 302, isCustom: true, sign: 'negative', customValues: {} },
  { id: 'p2_inc_nonop_zero', statement: 'income', section: 'Non-Operating & Tax', label: 'P2 Zero Grant Income', isMandatory: false, isVisible: true, order: 303, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_inc_unscoped_zero', statement: 'income', section: 'Custom Income Group', label: 'P2 Zero Extraordinary Gain', isMandatory: false, isVisible: true, order: 304, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_nca_zero', statement: 'balanceSheet', section: 'Non-Current Assets', label: 'P2 Zero Long Term Deposit', isMandatory: false, isVisible: true, order: 305, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_ca_zero', statement: 'balanceSheet', section: 'Current Assets', label: 'P2 Zero Prepaid Royalty', isMandatory: false, isVisible: true, order: 306, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_ncl_zero', statement: 'balanceSheet', section: 'Non-Current Liabilities', label: 'P2 Zero Lease Obligation', isMandatory: false, isVisible: true, order: 307, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_cl_zero', statement: 'balanceSheet', section: 'Current Liabilities', label: 'P2 Zero Accrued Cess', isMandatory: false, isVisible: true, order: 308, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_eq_zero', statement: 'balanceSheet', section: 'Equity', label: 'P2 Zero Revaluation Reserve', isMandatory: false, isVisible: true, order: 309, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_bs_unscoped_zero', statement: 'balanceSheet', section: 'Custom BS Group', label: 'P2 Zero Statutory Reserve', isMandatory: false, isVisible: true, order: 310, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_eq_stmt_zero', statement: 'equity', section: 'Equity Movements', label: 'P2 Zero Capital Contribution', isMandatory: false, isVisible: true, order: 311, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_cf_op_zero', statement: 'cashFlow', section: 'Operating Activities', label: 'P2 Zero Operating Adjustment', isMandatory: false, isVisible: true, order: 312, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_cf_inv_inflow', statement: 'cashFlow', section: 'Investing Activities', label: 'P2 Custom Inv Inflow', isMandatory: false, isVisible: true, order: 313, isCustom: true, sign: 'positive', customValues: { 2026: 15000 } },
  { id: 'p2_cf_inv_outflow', statement: 'cashFlow', section: 'Investing Activities', label: 'P2 Custom Inv Outflow', isMandatory: false, isVisible: true, order: 314, isCustom: true, sign: 'negative', customValues: { 2026: -8000 } },
  { id: 'p2_cf_fin_inflow', statement: 'cashFlow', section: 'Financing Activities', label: 'P2 Custom Fin Inflow', isMandatory: false, isVisible: true, order: 315, isCustom: true, sign: 'positive', customValues: { 2026: 22000 } },
  { id: 'p2_cf_fin_outflow', statement: 'cashFlow', section: 'Financing Activities', label: 'P2 Custom Fin Outflow', isMandatory: false, isVisible: true, order: 316, isCustom: true, sign: 'negative', customValues: { 2026: -5000 } },
  { id: 'p2_cf_unscoped_zero', statement: 'cashFlow', section: 'Custom CF Group', label: 'P2 Zero CF Special', isMandatory: false, isVisible: true, order: 317, isCustom: true, sign: 'positive', customValues: {} },
  { id: 'p2_fa_zero', statement: 'fixedAssets', section: 'Fixed Assets', label: 'P2 Zero Solar Array', isMandatory: false, isVisible: true, order: 318, isCustom: true, sign: 'positive', customValues: {} },
];

const phase2Cfg: StatementConfigItem[] = [...engine.DEFAULT_STATEMENT_CONFIG_ITEMS, ...phase2CustomItems];
const phase2Res = runPipeline(phase2Cfg);
const phase2Opts = { statementConfig: phase2Cfg, labelOverrides: {}, cellOverrides: {} };

// Verify Notes 5 and 9 retain zero-valued custom items
const p2Note5 = phase2Res.notes.find(n => n.noteNumber === 5)!;
const p2Note9 = phase2Res.notes.find(n => n.noteNumber === 9)!;
assert(p2Note5.tableData!.rows.some(r => r.label === 'P2 Zero Solar Array' && r.isCustom), 'Note 5 must tag and retain zero custom FA item');
assert(p2Note9.tableData!.rows.some(r => r.label === 'P2 Zero Capital Contribution' && r.isCustom), 'Note 9 must tag and retain zero custom Equity item');

capturedWorkbooks.length = 0;
capturedPdfText.length = 0;
exportsMod.clearCapturedDocxExportsForTest();

// Run all 3 complete suites + Notes across Excel, Word, PDF
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  phase2Res.inc,
  phase2Res.bs,
  phase2Res.cf,
  phase2Res.eq,
  phase2Res.fa,
  phase2Res.notes,
  'p2_complete.xlsx',
  phase2Res.dscr,
  phase2Opts
);
exportsMod.exportPreviousFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, phase2Res.prev.slice(0, 2), phase2Res.notes, phase2Opts);
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, phase2Res.proj, phase2Opts);

await exportsMod.exportCompletePackageWord(
  engine.INITIAL_COMPANY_PROFILE,
  phase2Res.inc,
  phase2Res.bs,
  phase2Res.cf,
  phase2Res.eq,
  phase2Res.fa,
  phase2Res.notes,
  'p2_complete.docx',
  phase2Res.dscr,
  phase2Opts
);
await exportsMod.exportPreviousFinancialsWord(engine.INITIAL_COMPANY_PROFILE, phase2Res.prev.slice(0, 2), phase2Res.notes, phase2Opts);
await exportsMod.exportProjectedFinancialsWord(engine.INITIAL_COMPANY_PROFILE, phase2Res.proj, phase2Opts);

exportsMod.exportCompletePackagePdf(
  engine.INITIAL_COMPANY_PROFILE,
  phase2Res.inc,
  phase2Res.bs,
  phase2Res.cf,
  phase2Res.eq,
  phase2Res.fa,
  phase2Res.notes,
  'p2_complete.pdf',
  phase2Res.dscr,
  phase2Opts
);
exportsMod.exportPreviousFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, phase2Res.prev.slice(0, 2), phase2Res.notes, phase2Opts);
exportsMod.exportProjectedFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, phase2Res.proj, phase2Opts);

assert.equal(capturedWorkbooks.length, 3, 'Expected 3 Phase 2 Excel workbooks');
const p2CompleteWb = capturedWorkbooks[0].wb;
const p2PrevWb = capturedWorkbooks[1].wb;
const p2ProjWb = capturedWorkbooks[2].wb;

[p2CompleteWb, p2PrevWb, p2ProjWb].forEach(wb => validateFormulaCells(wb));

const p2CompleteText = p2CompleteWb.SheetNames.map(s => xlsxCjs.utils.sheet_to_csv(p2CompleteWb.Sheets[s])).join('\n');
const p2PrevText = p2PrevWb.SheetNames.map(s => xlsxCjs.utils.sheet_to_csv(p2PrevWb.Sheets[s])).join('\n');
const p2ProjText = p2ProjWb.SheetNames.map(s => xlsxCjs.utils.sheet_to_csv(p2ProjWb.Sheets[s])).join('\n');

const p2DocxList = exportsMod.getCapturedDocxExportsForTest();
assert.equal(p2DocxList.length, 3, 'Expected 3 Phase 2 Word exports');
const p2CompleteDocxTxt = extractZipXmlText(p2DocxList[0].buffer!);
const p2PrevDocxTxt = extractZipXmlText(p2DocxList[1].buffer!);
const p2ProjDocxTxt = extractZipXmlText(p2DocxList[2].buffer!);

assert.equal(capturedPdfText.length, 3, 'Expected 3 Phase 2 PDF exports');
const p2CompletePdfTxt = capturedPdfText[0].text;
const p2PrevPdfTxt = capturedPdfText[1].text;
const p2ProjPdfTxt = capturedPdfText[2].text;

const pdfHasText = (pdfStr: string, needle: string) =>
  pdfStr.includes(needle) || pdfStr.replace(/\s+/g, '').includes(needle.replace(/\s+/g, ''));

for (const item of phase2CustomItems) {
  assert(p2CompleteText.includes(item.label), `Section 76 Excel missing custom item: ${item.label}`);
  assert(p2CompleteDocxTxt.includes(item.label), `Section 76 Word missing custom item: ${item.label}`);
  assert(pdfHasText(p2CompletePdfTxt, item.label), `Section 76 PDF missing custom item: ${item.label}`);

  assert(p2PrevText.includes(item.label), `Previous Excel missing custom item: ${item.label}`);
  assert(p2PrevDocxTxt.includes(item.label), `Previous Word missing custom item: ${item.label}`);
  assert(pdfHasText(p2PrevPdfTxt, item.label), `Previous PDF missing custom item: ${item.label}`);

  // All statements except dedicated Equity Changes (which Projected Format folds into BS Equity + CF Financing)
  if (item.statement !== 'equity' || item.id === 'p2_eq_stmt_zero') {
    assert(p2ProjText.includes(item.label), `Projected Excel missing custom item: ${item.label}`);
    assert(p2ProjDocxTxt.includes(item.label), `Projected Word missing custom item: ${item.label}`);
    assert(pdfHasText(p2ProjPdfTxt, item.label), `Projected PDF missing custom item: ${item.label}`);
  }
}

// Verify Projected Cash Flows Excel places Investing/Financing custom Inflows under Inflows: and Outflows under Outflows:
const projCfRows = xlsxCjs.utils.sheet_to_json<(string | number)[]>(p2ProjWb.Sheets['3. Cash Flows'], { header: 1 });
const projCfLabels = projCfRows.map(r => String(r[0] ?? ''));
const invHeaderIdx = projCfLabels.indexOf('2. CASH FLOW FROM INVESTING ACTIVITIES:');
const invOutIdx = projCfLabels.indexOf('Outflows:', invHeaderIdx);
const finHeaderIdx = projCfLabels.indexOf('3. CASH FLOW FROM FINANCIAL ACTIVITIES:');
const finOutIdx = projCfLabels.indexOf('Outflows:', finHeaderIdx);

const invInflowRowIdx = projCfLabels.indexOf('P2 Custom Inv Inflow');
const invOutflowRowIdx = projCfLabels.indexOf('P2 Custom Inv Outflow');
const finInflowRowIdx = projCfLabels.indexOf('P2 Custom Fin Inflow');
const finOutflowRowIdx = projCfLabels.indexOf('P2 Custom Fin Outflow');

assert(invInflowRowIdx > invHeaderIdx && invInflowRowIdx < invOutIdx, 'Projected CF Excel must place custom Investing inflow under Inflows:');
assert(invOutflowRowIdx > invOutIdx && invOutflowRowIdx < finHeaderIdx, 'Projected CF Excel must place custom Investing outflow under Outflows:');
assert(finInflowRowIdx > finHeaderIdx && finInflowRowIdx < finOutIdx, 'Projected CF Excel must place custom Financing inflow under Inflows:');
assert(finOutflowRowIdx > finOutIdx, 'Projected CF Excel must place custom Financing outflow under Outflows:');

// Verify Previous & Projected expanded Fixed Assets Excel schedules contain both standard & custom classes + live formulas
const p2PrevFaSheet = p2PrevWb.Sheets['5. Fixed Assets & Notes'];
const p2PrevFaLabels = xlsxCjs.utils.sheet_to_json<(string | number)[]>(p2PrevFaSheet, { header: 1 }).map(r => String(r[0] ?? ''));
assert(p2PrevFaLabels.includes('P2 Zero Solar Array'), 'Previous FA Excel must list custom FA class');
assert(p2PrevFaLabels.includes('Taka'), 'Previous FA Excel must retain Taka total row');

const p2ProjFaSheet = p2ProjWb.Sheets['5. Schedule-A PPE'];
const p2ProjFaLabels = xlsxCjs.utils.sheet_to_json<(string | number)[]>(p2ProjFaSheet, { header: 1 }).map(r => String(r[1] ?? ''));
assert(p2ProjFaLabels.includes('P2 Zero Solar Array'), 'Projected Schedule-A Excel must list custom FA class');
assert(p2ProjFaLabels.includes('Total'), 'Projected Schedule-A Excel must retain Total row');

// ============================================================================
// 12. COMPREHENSIVE DATE-WISE LOAN RECOGNITION, RESCHEDULING, MULTI-FACILITY, RECONCILIATION & 16-ITEM CHECKLIST
// ============================================================================
const parserMod = await import('./src/services/repaymentScheduleParser');

// (A) Dynamic Financial Year Bounds & Date Classification (June 30 & December 31)
assert.deepEqual(
  engine.getFinancialYearBounds(2025, 'June 30'),
  { fyStartDateISO: '2024-07-01', fyEndDateISO: '2025-06-30' }
);
assert.deepEqual(
  engine.getFinancialYearBounds(2026, 'December 31'),
  { fyStartDateISO: '2026-01-01', fyEndDateISO: '2026-12-31' }
);
assert.equal(engine.findFinancialYearForDate('2025-06-30', 'June 30'), 2025);
assert.equal(engine.findFinancialYearForDate('2025-07-01', 'June 30'), 2026);
assert.equal(engine.findFinancialYearForDate('2025-12-31', 'December 31'), 2025);
assert.equal(engine.findFinancialYearForDate('2026-01-01', 'December 31'), 2026);

// (B) Missing/Ambiguous Highlighting Without Fabrication + Inline User Correction
const incompleteSchedText = [
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t15/09/2025\t100000\t25000\t125000\t400000',
  'Installment\t15/05/2026\t400000\t20000\t420000\t0',
].join('\n');
const incompleteParsed = parserMod.parseRepaymentScheduleText(
  incompleteSchedText,
  'June 30',
  [2023, 2024, 2025, 2026],
  'Incomplete_Schedule.txt'
);
assert(
  (incompleteParsed.missingOrAmbiguousFields?.length ?? 0) > 0 &&
    incompleteParsed.missingOrAmbiguousFields!.some(f => f.key === 'disbursementDate'),
  'Missing disbursementDate must be highlighted rather than fabricated'
);
assert.equal(incompleteParsed.metadata.disbursementDate, undefined, 'Missing disbursement date must remain undefined (never fabricated)');

const correctedIncomplete = parserMod.applyScheduleMetadataCorrections(
  incompleteParsed,
  {
    disbursementDateRaw: '01/07/2025',
    rescheduledPrincipal: 500000,
    openingOutstandingPrincipal: 500000,
    originalLoanAmount: 650000,
    interval: 'Half-Yearly',
  },
  'June 30',
  [2023, 2024, 2025, 2026]
);
assert.equal(correctedIncomplete.metadata.effectiveDateISO, '2025-07-01');
assert.equal(correctedIncomplete.metadata.rescheduledPrincipal, 500000);
assert.equal(correctedIncomplete.metadata.interval, 'Half-Yearly');
assert(
  !(correctedIncomplete.missingOrAmbiguousFields || []).some(f => f.key === 'disbursementDate'),
  'Manual correction must clear missing disbursementDate flag'
);

// (C) Pre-Effective Row Exclusion & Explicit User Include Toggle
const preEffRows = [
  { id: 'pe1', installmentNo: 1, eventType: 'Installment', emiDateRaw: '15/06/2025', emiDateISO: '2025-06-15', financialYear: 2025, instPrincipal: 50000, instProfit: 10000, gestationPayment: 0, overdueGestation: 0, overdueProfit: 0, balance: 500000, totalInstallment: 60000 },
  { id: 'pe2', installmentNo: 2, eventType: 'Installment', emiDateRaw: '15/09/2025', emiDateISO: '2025-09-15', financialYear: 2026, instPrincipal: 250000, instProfit: 20000, gestationPayment: 0, overdueGestation: 0, overdueProfit: 0, balance: 250000, totalInstallment: 270000 },
  { id: 'pe3', installmentNo: 3, eventType: 'Installment', emiDateRaw: '15/05/2026', emiDateISO: '2026-05-15', financialYear: 2026, instPrincipal: 250000, instProfit: 15000, gestationPayment: 0, overdueGestation: 0, overdueProfit: 0, balance: 0, totalInstallment: 265000 },
];
const preEffMeta = {
  sourceFileName: 'pre_eff.csv',
  parserMethod: 'csv' as const,
  originalLoanAmount: 600000,
  openingOutstandingPrincipal: 500000,
  rescheduledPrincipal: 500000,
  investmentMade: 500000,
  disbursementDate: '01/08/2025',
  effectiveDate: '01/08/2025',
  effectiveDateISO: '2025-08-01',
  firstInstallmentDate: '15/09/2025',
  expiryDate: '15/05/2026',
  interval: 'Quarterly',
  dateFormatDetected: 'DD/MM/YYYY' as const,
  uploadedAt: '2026-01-01T00:00:00.000Z',
};
const preExcluded = rebuildScheduleSummaries(preEffRows, preEffMeta, 'June 30', [2024, 2025, 2026]);
assert.equal(preExcluded.preEffectiveDateRowsCount, 1, 'Pre-effective row before 2025-08-01 must be counted as excluded');
assert.equal(preExcluded.grandTotalPrincipal, 500000, 'Excluded pre-effective row must NOT be aggregated into rescheduled totals');
const preIncluded = parserMod.applyScheduleMetadataCorrections(preExcluded, { includePreEffectiveRows: true }, 'June 30', [2024, 2025, 2026]);
assert.equal(preIncluded.grandTotalPrincipal, 550000, 'Explicit toggle must include pre-effective installment row when user enables it');

// (D) Multi-Facility Schedule Extraction & Consolidation
const multiFacilityText = [
  'Facility: Term Loan I (Machinery)',
  'Investment Made\t600000',
  'Disbursement Date\t01/01/2026',
  'First Installment Date\t01/07/2026',
  'Expiry Date\t01/07/2027',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2026\t200000\t30000\t230000\t400000',
  'Installment\t01/01/2027\t200000\t20000\t220000\t200000',
  'Installment\t01/07/2027\t200000\t10000\t210000\t0',
  'Facility: Term Loan II (Working Capital Rescheduling)',
  'Investment Made\t400000',
  'Disbursement Date\t01/01/2026',
  'First Installment Date\t01/07/2026',
  'Expiry Date\t01/07/2027',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2026\t150000\t20000\t170000\t250000',
  'Installment\t01/01/2027\t150000\t15000\t165000\t100000',
  'Installment\t01/07/2027\t100000\t5000\t105000\t0',
].join('\n');
const multiParsed = parserMod.parseRepaymentScheduleText(
  multiFacilityText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027],
  'Multi_Facility.txt'
);
assert.equal(multiParsed.facilities?.length, 2, 'Parser must track 2 separate loan facilities independently');
const facSumPrincipal = multiParsed.facilities!.reduce((s, f) => s + f.grandTotalPrincipal, 0);
const facSumProfit = multiParsed.facilities!.reduce((s, f) => s + f.grandTotalProfit, 0);
assert.equal(facSumPrincipal, 1000000);
assert.equal(multiParsed.grandTotalPrincipal, facSumPrincipal, 'Consolidated principal must equal exact sum of separate facilities');
assert.equal(multiParsed.grandTotalProfit, facSumProfit, 'Consolidated profit must equal exact sum of separate facilities');

// (E) Mid-Year Effective Date Split (first_projected_fy), Subsequent Effective Date (subsequent_projected_fy), & Discrepancy Reconciliation
const midYearHistStore: Record<number, YearDataInput> = {
  2023: { ...engine.INITIAL_HISTORICAL_INPUTS[0], loanOpeningBalance: 2200000, actualAdditionalDisbursements: 0, actualPrincipalRepayments: 100000, longTermBorrowings: 2100000, hasCustomLongTermBorrowings: true },
  2024: { ...engine.INITIAL_HISTORICAL_INPUTS[1], actualAdditionalDisbursements: 0, actualPrincipalRepayments: 50000, longTermBorrowings: 2050000, hasCustomLongTermBorrowings: true },
  2025: { ...engine.INITIAL_HISTORICAL_INPUTS[2], actualAdditionalDisbursements: 0, actualPrincipalRepayments: 0, longTermBorrowings: 2050000, hasCustomLongTermBorrowings: true },
};
// Schedule has effective date 01/04/2026 (mid-year split inside FY 2026) and rescheduledPrincipal = 1,000,000 vs calculated historical closing = 2,050,000 -> reconciliation discrepancy = -1,050,000
const midYearSplitSched = parserMod.applyScheduleMetadataCorrections(
  multiParsed,
  { disbursementDateRaw: '01/04/2026' },
  'December 31',
  [2023, 2024, 2025, 2026, 2027]
);
const midYearResult = engine.implementRepaymentScheduleIntoModel({
  schedule: midYearSplitSched,
  historicalYearsStore: midYearHistStore,
  customProjectedOverrides: {
    2026: {
      ...engine.generateProjectedYears(midYearHistStore[2025], engine.DEFAULT_PROJECTION_ASSUMPTIONS)[0],
      preEffectiveActualDisbursements: 0,
      preEffectiveActualPrincipalRepayments: 50000,
      preEffectiveFinanceCost: 25000,
    },
  },
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028],
    projectedYearsCount: 3,
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
const midAllInputs = [
  ...midYearResult.assumptions.selectedHistoricalYears!.map(y => midYearResult.historicalYearsStore[y]),
  ...midYearResult.assumptions.selectedProjectedYears!.map(y => midYearResult.customProjectedOverrides[y]),
];
const midProj2026 = midAllInputs.find(y => y.year === 2026)!;
assert.equal(midProj2026.financingProceedsBorrowings, 0, 'First projected year rescheduling must have 0 fresh borrowing proceeds');
assert.equal(midProj2026.repaymentOfBorrowings, 400000, '2026 mid-year split must combine pre-effective actual (50k) + scheduled (350k)');
assert.equal(midProj2026.financeCost, 75000, '2026 mid-year split must combine pre-effective interest (25k) + scheduled profit (50k)');

const midLoanReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: midAllInputs,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: midYearResult.assumptions,
  parsedSchedule: midYearSplitSched,
  isScheduleImplemented: true,
});
assert.equal(midLoanReport.reconciliation.timingClassification, 'first_projected_fy');
assert.equal(midLoanReport.reconciliation.calculatedOutstandingPrincipal, 2000000);
assert.equal(midLoanReport.reconciliation.scheduleRescheduledPrincipal, 1000000);
assert.equal(midLoanReport.reconciliation.difference, -1000000);
assert.equal(midLoanReport.reconciliation.hasDiscrepancy, true, 'Discrepancy between historical closing (net of pre-effective repayment) and schedule principal must be flagged without altering books automatically');

// User override clears discrepancy cleanly
const resolvedLoanReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: midAllInputs,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: midYearResult.assumptions,
  parsedSchedule: multiParsed,
  isScheduleImplemented: true,
  verificationOverrides: { verifiedRescheduledPrincipalOverride: 1000000 },
});
assert.equal(resolvedLoanReport.reconciliation.hasDiscrepancy, false);
assert.equal(resolvedLoanReport.reconciliation.userVerifiedOverride, true);

// Subsequent Projected FY classification test (effective date in FY 2028)
const futureSchedText = [
  'Investment Made\t500000',
  'Disbursement Date\t01/04/2028',
  'First Installment Date\t01/07/2028',
  'Expiry Date\t01/10/2028',
  'Interval\tQuarterly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2028\t250000\t15000\t265000\t250000',
  'Installment\t01/10/2028\t250000\t10000\t260000\t0',
].join('\n');
const futureSched = parserMod.parseRepaymentScheduleText(futureSchedText, 'December 31', [2023, 2024, 2025, 2026, 2027, 2028], 'Future.txt');
const futureRes = engine.implementRepaymentScheduleIntoModel({
  schedule: futureSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, selectedProjectedYears: [2026, 2027, 2028], projectedYearsCount: 3 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
const futureOrdered = [
  ...futureRes.assumptions.selectedHistoricalYears!.map(y => futureRes.historicalYearsStore[y]),
  ...futureRes.assumptions.selectedProjectedYears!.map(y => futureRes.customProjectedOverrides[y]),
];
const futureReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: futureOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: futureRes.assumptions,
  parsedSchedule: futureSched,
  isScheduleImplemented: true,
});
assert.equal(futureReport.reconciliation.timingClassification, 'subsequent_projected_fy');
assert.equal(futureRes.customProjectedOverrides[2026].isScheduleLocked, false, 'Pre-effective 2026 must NOT be locked by future 2028 rescheduling');
assert.equal(futureRes.customProjectedOverrides[2028].repaymentOfBorrowings, 500000, '2028 must apply exact future rescheduled principal');

// (F) Unamortized Terminal Residual Preservation (SHORTFALL — Never Artificially Zeroed)
const partialText = [
  'Investment Made\t1000000',
  'Disbursement Date\t01/01/2026',
  'First Installment Date\t01/07/2026',
  'Expiry Date\t01/07/2027',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2026\t250000\t40000\t290000\t750000',
  'Installment\t01/01/2027\t250000\t30000\t280000\t500000',
  'Installment\t01/07/2027\t250000\t20000\t270000\t250000',
].join('\n');
const partialSched = parserMod.parseRepaymentScheduleText(partialText, 'December 31', [2023, 2024, 2025, 2026, 2027, 2028], 'Partial.txt');
assert.equal(partialSched.closingBalance, 250000, 'Partial schedule closing balance must preserve unamortized 250,000 residual');
const partialRes = engine.implementRepaymentScheduleIntoModel({
  schedule: partialSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, selectedProjectedYears: [2026, 2027, 2028], projectedYearsCount: 3 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
assert.equal(partialRes.customProjectedOverrides[2028].longTermBorrowings, 250000, 'Terminal 2028 must carry forward exact 250,000 unamortized residual without artificial zeroing');
const partialOrdered = [
  ...partialRes.assumptions.selectedHistoricalYears!.map(y => partialRes.historicalYearsStore[y]),
  ...partialRes.assumptions.selectedProjectedYears!.map(y => partialRes.customProjectedOverrides[y]),
];
const partialReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: partialOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: partialRes.assumptions,
  parsedSchedule: partialSched,
  isScheduleImplemented: true,
});
assert.equal(partialReport.finalZeroBalance.status, 'SHORTFALL');
assert.equal(partialReport.finalZeroBalance.isZeroBalanced, false);
assert.equal(partialReport.finalZeroBalance.actualFinalProjectedClosingLoan, 250000);
const partialFa = engine.calculateScheduleOfFixedAssets(partialOrdered);
const partialInc = engine.calculateIncomeStatement(partialOrdered, partialFa);
const partialCf = engine.calculateCashFlowStatement(partialOrdered, partialInc, partialFa);
const partialEq = engine.calculateEquityStatement(partialOrdered, partialInc);
const partialBs = engine.calculateBalanceSheet(partialOrdered, partialEq, partialFa, partialCf, undefined, partialInc);
const partialDscr = engine.calculateDebtServiceCoverage(partialOrdered, partialInc, partialBs, partialCf, partialSched);
const partialAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: partialOrdered,
  incomeStatements: partialInc,
  balanceSheets: partialBs,
  cashFlowStatements: partialCf,
  equityStatements: partialEq,
  fixedAssetsSchedule: partialFa,
  debtServiceCoverage: partialDscr,
  assumptions: partialRes.assumptions,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: partialSched,
  isScheduleImplemented: true,
  loanIntegrationReport: partialReport,
});
assert(
  partialAudit.findings.some(f => f.id.startsWith('audit-final-year-lt-unamortized-') && f.requiresManualVerification),
  'Audit engine must flag unamortized residual requiring manual verification instead of silently zeroing'
);

// (G) Clean 16-Item Pre-Output Validation Checklist + Note 7.00 Roll-Forward Parity + Multi-Format Exports
const cleanAbabilLoanReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: ababilOrdered,
  companyProfile: engine.INITIAL_COMPANY_PROFILE,
  assumptions: ababilResult.assumptions,
  parsedSchedule: ababilSched,
  isScheduleImplemented: true,
});
assert.equal(cleanAbabilLoanReport.checklist.length, 16, 'Checklist must contain exactly 16 mandatory items (CHK-01..CHK-16)');
for (let c = 1; c <= 16; c++) {
  const expectedCode = `CHK-${String(c).padStart(2, '0')}`;
  assert(cleanAbabilLoanReport.checklist.some(item => item.code === expectedCode), `Checklist missing ${expectedCode}`);
}
assert.equal(cleanAbabilLoanReport.finalZeroBalance.status, 'EXACT_ZERO', 'Clean ABABIL must satisfy Final Zero-Balance Validation');
assert.equal(cleanAbabilLoanReport.finalZeroBalance.isZeroBalanced, true);

// Note 7.00 Projected Format Roll-Forward rows
const abQuantNotes = engine.buildProjectedQuantNoteRows(abProj);
const note7Row = abQuantNotes.find(r => r.noteNo === '7.00')!;
const note7Open = abQuantNotes.find(r => r.label.includes('Opening Long-Term Loan'))!;
const note7Repaid = abQuantNotes.find(r => r.label.includes('Principal Repayment'))!;
assert(note7Row && note7Open && note7Repaid, 'Projected Quant Notes must include Note 7.00 and its indented Roll-Forward lines');
const maxAbProjIdx = abProj.reduce((bestIdx, cur, idx, arr) => (cur.year > arr[bestIdx].year ? idx : bestIdx), 0);
assert.equal(note7Row.values[maxAbProjIdx], 0, 'Final year Note 7.00 Closing Loan must be 0');

// Excel / Word / PDF Export integration with loanIntegrationReport & Multi-Facility sheet
capturedWorkbooks.length = 0;
capturedPdfText.length = 0;
exportsMod.clearCapturedDocxExportsForTest();

exportsMod.exportRepaymentScheduleExcel(engine.INITIAL_COMPANY_PROFILE, multiParsed, undefined, 'multi_sched.xlsx', resolvedLoanReport);
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abInc,
  abBs,
  abCf,
  abEq,
  abFa,
  abNotes,
  'ab_complete_audit.xlsx',
  abDscr,
  undefined,
  ababilSched,
  cleanAbabilLoanReport
);
exportsMod.exportProjectedFinancialsExcel(
  engine.INITIAL_COMPANY_PROFILE,
  abProj,
  undefined,
  undefined,
  ababilSched,
  abDscr,
  cleanAbabilLoanReport
);

await exportsMod.exportRepaymentScheduleWord(engine.INITIAL_COMPANY_PROFILE, multiParsed, undefined, 'multi_sched.docx', resolvedLoanReport);
exportsMod.exportRepaymentSchedulePdf(engine.INITIAL_COMPANY_PROFILE, multiParsed, undefined, 'multi_sched.pdf', resolvedLoanReport);

assert.equal(capturedWorkbooks.length, 3, 'Expected 3 Section 12 Excel workbooks');
capturedWorkbooks.forEach(({ wb }) => validateFormulaCells(wb));
assert(capturedWorkbooks[0].wb.SheetNames.some(s => s.startsWith('Fac 1')), 'Multi-facility Excel export must include separate Fac 1 sheet');
assert(capturedWorkbooks[0].wb.SheetNames.includes('Loan Audit & Roll-Forward'), 'Schedule Excel export must include Loan Audit & Roll-Forward sheet');
assert(capturedWorkbooks[1].wb.SheetNames.includes('9. Loan Roll-Forward & Audit'), 'Complete Package Excel export must include 9. Loan Roll-Forward & Audit sheet');
assert(capturedWorkbooks[2].wb.SheetNames.includes('Loan Roll-Forward & Audit'), 'Projected Financials Excel export must include Loan Roll-Forward & Audit sheet');

const s12Docx = exportsMod.getCapturedDocxExportsForTest();
assert.equal(s12Docx.length, 1);
const s12DocxText = extractZipXmlText(s12Docx[0].buffer!);
assert(s12DocxText.includes('CHK-16') && s12DocxText.includes('MULTI-FACILITY LOAN BREAKDOWN'), 'Schedule Word export must include multi-facility breakdown & 16-item checklist');
assert.equal(capturedPdfText.length, 1);
assert(pdfHasText(capturedPdfText[0].text, 'CHK-16'), 'Schedule PDF export must include CHK-16 checklist');

// ============================================================================
// 13. DISBURSEMENT-DATE-ANCHORED INTEREST RATE, PRE-RESCHEDULING ADJUSTMENTS & PROJECTED NIL LOAN TESTS
// ============================================================================

// (A) ABABIL mathematical row-implied interest rate inference (15.50% Actual/360) + explicit header extraction
assert.equal(ababilSched.metadata.impliedAnnualProfitRatePct, 15.5, 'ABABIL schedule must mathematically infer 15.50% p.a.');
assert.equal(ababilSched.metadata.interestBasisDetected, 'Actual/360', 'ABABIL schedule must detect Actual/360 profit basis');

const customRateSchedText = [
  'Opening Outstanding Principal\t1000000',
  'Rescheduled Principal\t1120000',
  'Interest Rate\t12.00%',
  'Disbursement Date\t01/01/2027',
  'First Installment Date\t01/07/2027',
  'Expiry Date\t01/07/2028',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Disbursement\t01/01/2027\t0\t0\t1120000\t0',
  'Installment\t01/07/2027\t360000\t67200\t427200\t760000',
  'Installment\t01/01/2028\t380000\t45600\t425600\t380000',
  'Installment\t01/07/2028\t380000\t22800\t402800\t0',
].join('\n');
const customRateSched = parserMod.parseRepaymentScheduleText(
  customRateSchedText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029],
  'Custom_Rate_12Pct.txt'
);
assert.equal(customRateSched.metadata.annualProfitRatePct, 12, 'Header Interest Rate 12.00% must be extracted');
const customRateRes = engine.implementRepaymentScheduleIntoModel({
  schedule: customRateSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, selectedProjectedYears: [2026, 2027, 2028, 2029], projectedYearsCount: 4 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
assert.equal(customRateRes.assumptions.loanInterestRatePct, 12, 'Implemented assumptions must adopt schedule rate 12.00%');
assert.equal(customRateRes.historicalYearsStore[2025].longTermBorrowings, 1000000, 'Previous FY 2025 LT Loan must reflect Opening Outstanding Principal (1,000,000)');
assert.equal(customRateRes.customProjectedOverrides[2026].financeCost, 120000, 'Pre-rescheduling FY 2026 Finance Cost must be 12% of 1,000,000 = 120,000');
assert.equal(customRateRes.customProjectedOverrides[2026].longTermBorrowings, 1120000, 'Pre-rescheduling FY 2026 closing LT Loan must bridge up to Rescheduled Principal (1,120,000) before 01/01/2027');
assert.equal(customRateRes.customProjectedOverrides[2028].longTermBorrowings, 0, 'Schedule terminal FY 2028 LT Loan must be NIL (0)');
assert.equal(customRateRes.customProjectedOverrides[2029].longTermBorrowings, 0, 'Post-schedule FY 2029 LT Loan must remain NIL (0)');

// (B) Automatic pro-rata pre-effective Finance Cost on Mid-Year Disbursement Date (01/07/2026) + Audit lock parity
const midAutoSchedText = [
  'Investment Made\t1000000',
  'Interest Rate\t12.00%',
  'Disbursement Date\t01/07/2026',
  'First Installment Date\t31/12/2026',
  'Expiry Date\t31/12/2027',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Disbursement\t01/07/2026\t0\t0\t1000000\t0',
  'Installment\t31/12/2026\t400000\t60000\t460000\t600000',
  'Installment\t30/06/2027\t300000\t36000\t336000\t300000',
  'Installment\t31/12/2027\t300000\t18000\t318000\t0',
].join('\n');
const midAutoSched = parserMod.parseRepaymentScheduleText(
  midAutoSchedText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028],
  'MidYear_Auto_ProRata.txt'
);
const midAutoRes = engine.implementRepaymentScheduleIntoModel({
  schedule: midAutoSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, selectedProjectedYears: [2026, 2027, 2028], projectedYearsCount: 3 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
const midAuto2026 = midAutoRes.customProjectedOverrides[2026];
// 2026-01-01 -> 2026-07-01 = 181 days out of 365 days on 1,000,000 @ 12% = 59,506.85
const expectedAutoPreFin = Math.round(((1000000 * 0.12 * (181 / 365)) + Number.EPSILON) * 100) / 100;
assert(Math.abs((midAuto2026.preEffectiveFinanceCost ?? 0) - expectedAutoPreFin) < 0.05, 'Must auto-calculate pro-rata pre-effective Finance Cost');
assert(Math.abs(midAuto2026.financeCost - (60000 + expectedAutoPreFin)) < 0.05, '2026 Finance Cost must combine auto pre-effective interest + scheduled profit');
assert.equal(midAuto2026.scheduleFinanceCostLocked, midAuto2026.financeCost, 'scheduleFinanceCostLocked must match combined pre-effective + scheduled Finance Cost');
assert.equal(midAutoRes.customProjectedOverrides[2028].longTermBorrowings, 0, 'Final Projected Year LT Loan must be NIL (0)');

const midAutoOrdered = [
  ...midAutoRes.assumptions.selectedHistoricalYears!.map(y => midAutoRes.historicalYearsStore[y]),
  ...midAutoRes.assumptions.selectedProjectedYears!.map(y => midAutoRes.customProjectedOverrides[y]),
];
const midAutoFa = engine.calculateScheduleOfFixedAssets(midAutoOrdered);
const midAutoInc = engine.calculateIncomeStatement(midAutoOrdered, midAutoFa);
const midAutoCf = engine.calculateCashFlowStatement(midAutoOrdered, midAutoInc, midAutoFa);
const midAutoEq = engine.calculateEquityStatement(midAutoOrdered, midAutoInc);
const midAutoBs = engine.calculateBalanceSheet(midAutoOrdered, midAutoEq, midAutoFa, midAutoCf, undefined, midAutoInc);
const midAutoValIssues = engine.validateFinancialModel(midAutoOrdered, midAutoInc, midAutoBs, midAutoCf, midAutoEq, midAutoFa);
const midAutoValErrors = midAutoValIssues.filter(i => i.severity === 'error');
assert.equal(midAutoValErrors.length, 0, `Mid-year auto pro-rata model must validate cleanly, got: ${midAutoValErrors.map(e => e.message).join('; ')}`);
const midAutoDscr = engine.calculateDebtServiceCoverage(midAutoOrdered, midAutoInc, midAutoBs, midAutoCf, midAutoSched);
const midAutoReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: midAutoOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: midAutoRes.assumptions,
  parsedSchedule: midAutoSched,
  isScheduleImplemented: true,
});
assert.equal(midAutoReport.reconciliation.applicableInterestRatePct, 12);
assert.equal(midAutoReport.reconciliation.preEffectiveDays, 181);
assert.equal(midAutoReport.finalZeroBalance.isZeroBalanced, true);
assert(midAutoBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every BS year must balance 0.00');
assert(midAutoCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every CF year must be RECONCILED');

const midAutoAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: midAutoOrdered,
  incomeStatements: midAutoInc,
  balanceSheets: midAutoBs,
  cashFlowStatements: midAutoCf,
  equityStatements: midAutoEq,
  fixedAssetsSchedule: midAutoFa,
  debtServiceCoverage: midAutoDscr,
  assumptions: midAutoRes.assumptions,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: midAutoSched,
  isScheduleImplemented: true,
  loanIntegrationReport: midAutoReport,
});
assert(!midAutoAudit.findings.some(f => f.id.startsWith('audit-sched-lock-')), 'Mid-year split lock check must NOT trigger false lock deviation');

// (C) Driver auto-fill after schedule implementation must preserve schedule-locked debt & terminal NIL LT Borrowings
const afterDriverSeries = engine.calculateDriverAutoFillSeries(
  'salesRevenue',
  2026,
  2000000,
  midAutoOrdered.map(y => y.year),
  midAutoRes.assumptions,
  midAutoOrdered,
  10
);
const afterDriverYears = engine.recalculateAllYearsWithUpdatedDriver(midAutoOrdered, 'salesRevenue', afterDriverSeries, midAutoRes.assumptions);
assert.equal(afterDriverYears.find(y => y.year === 2027)!.longTermBorrowings, 0, '2027 schedule-locked LT must stay 0 after sales driver auto-fill');
assert.equal(afterDriverYears.find(y => y.year === 2028)!.longTermBorrowings, 0, 'Terminal 2028 LT must stay NIL (0) after sales driver auto-fill');

// (D) Gestation / Disbursement-only effective FY (01/12/2026 Disb, 01/01/2027 1st EMI) preserves pre-effective 2026 Finance Cost & settles to NIL
const gestSchedText = [
  'Investment Made\t600000',
  'Interest Rate\t10.00%',
  'Disbursement Date\t01/12/2026',
  'First Installment Date\t01/01/2027',
  'Expiry Date\t01/07/2027',
  'Interval\tHalf-Yearly',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Disbursement\t01/12/2026\t0\t0\t0\t600000',
  'Installment\t01/01/2027\t300000\t30000\t330000\t300000',
  'Installment\t01/07/2027\t300000\t15000\t315000\t0',
].join('\n');
const gestSched = parserMod.parseRepaymentScheduleText(
  gestSchedText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028],
  'Gestation_Dec_Disb.txt'
);
const gestRes = engine.implementRepaymentScheduleIntoModel({
  schedule: gestSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: { ...engine.DEFAULT_PROJECTION_ASSUMPTIONS, selectedProjectedYears: [2026, 2027, 2028], projectedYearsCount: 3 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
assert(gestRes.customProjectedOverrides[2026].financeCost > 50000, 'Gestation FY 2026 must recognize Jan–Nov pre-rescheduling Finance Cost instead of 0');
assert.equal(gestRes.customProjectedOverrides[2026].longTermBorrowings, 600000, 'Gestation FY 2026 closing LT must equal 600,000');
assert.equal(gestRes.customProjectedOverrides[2028].longTermBorrowings, 0, 'Final FY 2028 LT must be NIL (0)');

// ============================================================================
// 14. INVESTMENT MADE INCORPORATION, GRADUAL PROJECTED LOAN REDUCTION & FINAL-YEAR NIL VERIFICATION
// ============================================================================
pdfHookActive = true;

// (A) Parse 'Investment Made:' with currency prefix & parenthetical unit cleanly
const invMadeScheduleText = [
  'Investment Made (BDT) : Tk. 15,00,000.00',
  'Interest Rate : 11.50%',
  'Interval : Half-Yearly',
  'Disbursement Date : 01/01/2026',
  '1st Installment Date : 01/07/2026',
  'Expiry Date : 01/07/2028',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tBalance\tTotal',
  'Installment\t01/07/2026\t250000\t86250\t1250000\t336250',
  'Installment\t01/01/2027\t250000\t71875\t1000000\t321875',
  'Installment\t01/07/2027\t250000\t57500\t750000\t307500',
  'Installment\t01/01/2028\t375000\t43125\t375000\t418125',
  'Installment\t01/07/2028\t375000\t21562.50\t0\t396562.50',
].join('\n');

const invMadeSched = parserMod.parseRepaymentScheduleText(
  invMadeScheduleText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030],
  'Investment_Made_Schedule.txt'
);
assert.equal(invMadeSched.metadata.investmentMade, 1500000, 'Parser must extract exact Investment Made (1,500,000)');
assert.equal(invMadeSched.grandTotalPrincipal, 1500000, 'Schedule total Inst. Principal must equal 1,500,000');

const invMadeRes = engine.implementRepaymentScheduleIntoModel({
  schedule: invMadeSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028, 2029, 2030],
    projectedYearsCount: 5,
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});

const invOrdered = [
  ...invMadeRes.assumptions.selectedHistoricalYears!.map(y => invMadeRes.historicalYearsStore[y]),
  ...invMadeRes.assumptions.selectedProjectedYears!.map(y => invMadeRes.customProjectedOverrides[y]),
];
const invFa = engine.calculateScheduleOfFixedAssets(invOrdered);
const invInc = engine.calculateIncomeStatement(invOrdered, invFa);
const invCf = engine.calculateCashFlowStatement(invOrdered, invInc, invFa);
const invEq = engine.calculateEquityStatement(invOrdered, invInc);
const invBs = engine.calculateBalanceSheet(invOrdered, invEq, invFa, invCf, undefined, invInc);
const invProj = engine.buildProjectedFormatData(invOrdered, invInc, invBs, invCf, invEq, invFa);
const invProjAsc = [...invProj].sort((a, b) => a.year - b.year);

// Verify exact opening = Investment Made (1,500,000), gradual annual deductions, and NIL (0) closing in final year
assert.equal(invProjAsc[0].note7LoanOpening, 1500000, 'First projected year opening loan must equal exact Investment Made (1,500,000)');
assert.equal(invProjAsc[0].note7LoanRepaid, 250000, '2026 principal repayment must equal 250,000');
assert.equal(invProjAsc[0].longTermLoan, 1250000, '2026 closing Long Term Loan must equal 1,500,000 - 250,000 = 1,250,000');
assert.equal(invProjAsc[1].note7LoanOpening, 1250000, '2027 opening loan must equal 2026 closing (1,250,000)');
assert.equal(invProjAsc[1].note7LoanRepaid, 500000, '2027 principal repayment must equal 500,000');
assert.equal(invProjAsc[1].longTermLoan, 750000, '2027 closing Long Term Loan must equal 1,250,000 - 500,000 = 750,000');
assert.equal(invProjAsc[2].note7LoanOpening, 750000, '2028 opening loan must equal 2027 closing (750,000)');
assert.equal(invProjAsc[2].note7LoanRepaid, 750000, '2028 principal repayment must equal 750,000');
assert.equal(invProjAsc[2].longTermLoan, 0, '2028 closing Long Term Loan must become NIL (0)');
assert.equal(invProjAsc[invProjAsc.length - 1].longTermLoan, 0, 'Final projected year Long Term Loan must remain NIL (0)');
assert(invBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every BS year with Investment Made loan adjustment must balance 0.00');
assert(invCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every CF year with Investment Made loan adjustment must reconcile');

// (B) Cumulative post-effective authorized additions continuity across multiple schedule years
const cumAddRes = engine.implementRepaymentScheduleIntoModel({
  schedule: invMadeSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028],
    projectedYearsCount: 3,
  },
  verificationOverrides: {
    authorizedAdditionalBorrowingsByYear: { 2027: 100000 },
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: false,
});
assert.equal(cumAddRes.customProjectedOverrides[2027].longTermBorrowings, 850000, '2027 LT Loan must reflect sched closing 750k + authorized addition 100k');
assert.equal(cumAddRes.customProjectedOverrides[2028].longTermBorrowings, 100000, '2028 LT Loan must preserve cumulative authorized addition 100k rather than dropping it');

// ============================================================================
// 15. RECLASSIFICATION OF OTHER NON-CURRENT LIABILITIES INTO LONG TERM LOAN
// ============================================================================
// (A) Complete removal from statement configuration defaults & override map & persisted config sanitization
assert(
  !engine.DEFAULT_STATEMENT_CONFIG_ITEMS.some(i => i.id === 'bs_otherNonCurrentLiabilities' || /Other Non-Current Liabilities/i.test(i.label)),
  'DEFAULT_STATEMENT_CONFIG_ITEMS must not contain Other Non-Current Liabilities'
);
assert(
  !Object.prototype.hasOwnProperty.call(engine.STATEMENT_CONFIG_TO_OVERRIDE_KEY, 'bs_otherNonCurrentLiabilities'),
  'STATEMENT_CONFIG_TO_OVERRIDE_KEY must not contain bs_otherNonCurrentLiabilities'
);
const legacySanitizedCfg = engine.mergeSavedStatementConfigWithDefaults([
  ...engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  {
    id: 'bs_otherNonCurrentLiabilities',
    statement: 'balanceSheet',
    section: 'Non-Current Liabilities',
    label: 'Other Non-Current Liabilities',
    isMandatory: false,
    isVisible: true,
    order: 14,
  },
]);
assert(
  !legacySanitizedCfg.some(i => i.id === 'bs_otherNonCurrentLiabilities'),
  'mergeSavedStatementConfigWithDefaults must strip legacy bs_otherNonCurrentLiabilities'
);

// (B) Year-wise reclassification into Long-Term Loan across both Previous & Projected statements
// Create a model with high Fixed Assets across both historical and projected years so rawNonCurrentGap < 0
const reclassHist = engine.INITIAL_HISTORICAL_INPUTS.map(h => ({
  ...h,
  fixedAssetsGross: h.fixedAssetsGross * 4,
}));
const reclassProjAssumptions: typeof engine.DEFAULT_PROJECTION_ASSUMPTIONS = {
  ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  selectedProjectedYears: [2026, 2027, 2028],
  projectedYearsCount: 3,
};
const reclassProj = engine.generateProjectedYears(reclassHist[reclassHist.length - 1], reclassProjAssumptions).map(p => ({
  ...p,
  fixedAssetsGross: p.fixedAssetsGross * 4,
}));
const reclassOrdered = [...reclassHist, ...reclassProj];
const rcFa = engine.calculateScheduleOfFixedAssets(reclassOrdered);
const rcInc = engine.calculateIncomeStatement(reclassOrdered, rcFa);
const rcCf = engine.calculateCashFlowStatement(reclassOrdered, rcInc, rcFa);
const rcEq = engine.calculateEquityStatement(reclassOrdered, rcInc);
const rcBs = engine.calculateBalanceSheet(reclassOrdered, rcEq, rcFa, rcCf, undefined, rcInc);
const rcPrev = engine.buildPreviousFormatData(reclassOrdered, rcInc, rcBs, rcCf, rcEq, rcFa);
const rcProjFmt = engine.buildProjectedFormatData(reclassOrdered, rcInc, rcBs, rcCf, rcEq, rcFa);
const rcNotes = engine.generateNotesToFinancialStatements(
  engine.INITIAL_COMPANY_PROFILE,
  reclassOrdered.map(y => y.year),
  rcInc,
  rcBs,
  rcCf,
  rcFa
);

assert.equal(rcBs.length, 6, 'Reclassification model must cover 3 historical + 3 projected years');
rcBs.forEach((b, idx) => {
  const inp = reclassOrdered[idx];
  const eq = rcEq[idx];
  const fa = rcFa[idx];
  const cf = rcCf[idx];
  const expectedAssetSumBeforePlug = cf.closingCashCalculated + inp.tradeReceivables + inp.otherReceivables + inp.closingInventory + inp.otherCurrentAssets + fa.totalNetBookValue + inp.intangibleAssets;
  const expectedBaseLiabEqBeforePlug = b.totalCurrentLiabilities + inp.longTermBorrowings + (eq.closingShareCapital + eq.closingRetainedEarnings + eq.closingReserves);
  const expectedGap = Math.round((expectedBaseLiabEqBeforePlug - expectedAssetSumBeforePlug) * 100) / 100;
  assert(expectedGap < 0, `Year ${b.year} should trigger negative non-current gap for reclassification test, got ${expectedGap}`);
  const expectedReclassified = Math.abs(expectedGap);
  const expectedTotalLT = Math.round((inp.longTermBorrowings + expectedReclassified) * 100) / 100;
  assert(
    Math.abs(b.longTermBorrowings - expectedTotalLT) < 0.01,
    `Year ${b.year} BS Long-Term Borrowings (${b.longTermBorrowings}) must equal original LT (${inp.longTermBorrowings}) + reclassified ONCL (${expectedReclassified}) = ${expectedTotalLT}`
  );
  assert(
    Math.abs(b.totalNonCurrentLiabilities - b.longTermBorrowings) < 0.01,
    `Year ${b.year} Total Non-Current Liabilities must equal reclassified Long-Term Borrowings`
  );
  assert(
    Math.abs(b.totalLiabilities - (b.totalCurrentLiabilities + expectedTotalLT)) < 0.01,
    `Year ${b.year} Total Liabilities must remain strictly unchanged`
  );
  assert(Math.abs(b.balanceCheck) < 0.01, `Year ${b.year} BS must balance 0.00 after reclassification`);
  assert(!('otherNonCurrentLiabilities' in b), `Year ${b.year} BalanceSheetYear must not expose otherNonCurrentLiabilities`);
});

rcPrev.forEach(p => {
  const bsYr = rcBs.find(b => b.year === p.year)!;
  assert.equal(p.longTermLoan, bsYr.longTermBorrowings, `Previous Format ${p.year} Long Term Loan must match reclassified BS LT Borrowings`);
  assert(!('otherNonCurrentLiabilities' in p), `Previous Format ${p.year} must not expose otherNonCurrentLiabilities`);
});
rcProjFmt.forEach(p => {
  const bsYr = rcBs.find(b => b.year === p.year)!;
  assert.equal(p.longTermLoan, bsYr.longTermBorrowings, `Projected Format ${p.year} Long Term Loan must match reclassified BS LT Borrowings`);
  assert(!('otherNonCurrentLiabilities' in p), `Projected Format ${p.year} must not expose otherNonCurrentLiabilities`);
});

// Verify exports (Excel, Word, PDF builders & workbooks) omit 'Other Non-Current Liabilities' completely
const rcSyncBsRows = exportsMod.buildSyncBalanceTextRows(rcBs);
assert(!rcSyncBsRows.some(r => /Other Non-Current Liabilities/i.test(String(r[0]))), 'Section 76 BS export rows must not contain Other Non-Current Liabilities');
const rcPrevText = exportsMod.buildPreviousTextTables(rcPrev);
assert(!rcPrevText.bsRows.some(r => /Other Non-Current Liabilities/i.test(String(r[0]))), 'Previous Word/PDF BS rows must not contain Other Non-Current Liabilities');
const rcProjText = exportsMod.buildProjectedTextTables(rcProjFmt);
assert(!rcProjText.bsRows.some(r => /Other Non-Current Liabilities/i.test(String(r[0]))), 'Projected Word/PDF BS rows must not contain Other Non-Current Liabilities');

capturedWorkbooks.length = 0;
exportsMod.clearCapturedDocxExportsForTest();
exportsMod.exportCompletePackageExcel(engine.INITIAL_COMPANY_PROFILE, rcInc, rcBs, rcCf, rcEq, rcFa, rcNotes, 'reclass_complete.xlsx');
exportsMod.exportPreviousFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, rcPrev, rcNotes, 'reclass_previous.xlsx');
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, rcProjFmt, 'reclass_projected.xlsx');
assert.equal(capturedWorkbooks.length, 3, 'Expected 3 Excel workbooks for reclassification check');
for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const aoa = xlsxCjs.utils.sheet_to_json(ws, { header: 1, defval: '' }) as unknown[][];
    const hasOldLine = aoa.some(row => row.some(cell => /Other Non-Current Liabilities/i.test(String(cell))));
    assert(!hasOldLine, `Excel ${filename} sheet "${sheetName}" must not contain Other Non-Current Liabilities`);
  }
}

await exportsMod.exportCompletePackageWord(engine.INITIAL_COMPANY_PROFILE, rcInc, rcBs, rcCf, rcEq, rcFa, rcNotes, 'reclass_complete.docx');
await exportsMod.exportPreviousFinancialsWord(engine.INITIAL_COMPANY_PROFILE, rcPrev, rcNotes, 'reclass_previous.docx');
await exportsMod.exportProjectedFinancialsWord(engine.INITIAL_COMPANY_PROFILE, rcProjFmt, 'reclass_projected.docx');
const rcDocx = exportsMod.getCapturedDocxExportsForTest();
assert.equal(rcDocx.length, 3, 'Expected 3 Word documents for reclassification check');
exportsMod.exportCompletePackagePdf(engine.INITIAL_COMPANY_PROFILE, rcInc, rcBs, rcCf, rcEq, rcFa, rcNotes, 'reclass_complete.pdf');
exportsMod.exportPreviousFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, rcPrev, rcNotes, 'reclass_previous.pdf');
exportsMod.exportProjectedFinancialsPdf(engine.INITIAL_COMPANY_PROFILE, rcProjFmt, 'reclass_projected.pdf');

// ============================================================================
// 16. PERIOD INTEREST ADJUSTMENT FROM DISBURSEMENT DATE TO REPORTING DATE (PREVIOUS & PROJECTED -> NIL)
// ============================================================================
// (A) Previous-year mid-year disbursement (01/07/2024) with capitalized period interest into amortized schedule (1,000,000 -> 1,180,000 -> 0 NIL)
const histDisbCapSchedText = [
  'Investment Made\t1000000',
  'Interest Rate\t12.00%',
  'Disbursement Date\t01/07/2024',
  'First Installment Date\t01/07/2026',
  'Expiry Date\t01/07/2028',
  'Interval\tAnnually',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2026\t400000\t70800\t470800\t780000',
  'Installment\t01/07/2027\t400000\t93600\t493600\t380000',
  'Installment\t01/07/2028\t380000\t45600\t425600\t0',
].join('\n');

const histDisbCapSched = parserMod.parseRepaymentScheduleText(
  histDisbCapSchedText,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030],
  'Hist_Disb_Capitalized_2024.txt'
);
assert.equal(histDisbCapSched.metadata.investmentMade, 1000000, 'Must preserve original Investment Made (1,000,000)');
assert.equal(histDisbCapSched.metadata.openingOutstandingPrincipal, 1000000, 'Must extract original disbursed balance as openingOutstandingPrincipal');
assert.equal(histDisbCapSched.metadata.rescheduledPrincipal, 1180000, 'Must detect interest-adjusted amortized schedule total (1,180,000)');
assert.equal(histDisbCapSched.isValid, true, 'Schedule must parse validly');
assert.equal(histDisbCapSched.validationWarnings.some(w => /Balance variance/i.test(w)), false, 'Schedule running balances must reconcile with 0 discrepancies');

const histDisbCapRes = engine.implementRepaymentScheduleIntoModel({
  schedule: histDisbCapSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028, 2029, 2030],
    projectedYearsCount: 5,
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});

const histDisbOrdered = [
  ...histDisbCapRes.assumptions.selectedHistoricalYears!.map(y => histDisbCapRes.historicalYearsStore[y]),
  ...histDisbCapRes.assumptions.selectedProjectedYears!.map(y => histDisbCapRes.customProjectedOverrides[y]),
];
const hdFa = engine.calculateScheduleOfFixedAssets(histDisbOrdered);
const hdInc = engine.calculateIncomeStatement(histDisbOrdered, hdFa);
const hdCf = engine.calculateCashFlowStatement(histDisbOrdered, hdInc, hdFa);
const hdEq = engine.calculateEquityStatement(histDisbOrdered, hdInc);
const hdBs = engine.calculateBalanceSheet(histDisbOrdered, hdEq, hdFa, hdCf, undefined, hdInc);
const hdDscr = engine.calculateDebtServiceCoverage(histDisbOrdered, hdInc, hdBs, hdCf, histDisbCapSched);
const hdNotes = engine.generateNotesToFinancialStatements(
  { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  histDisbOrdered.map(y => y.year),
  hdInc,
  hdBs,
  hdCf,
  hdFa
);
const hdPrev = engine.buildPreviousFormatData(histDisbOrdered, hdInc, hdBs, hdCf, hdEq, hdFa, undefined, 'December 31');
const hdProj = engine.buildProjectedFormatData(histDisbOrdered, hdInc, hdBs, hdCf, hdEq, hdFa, undefined, 'December 31');

// 2024 leap year: 01/07/2024 to 31/12/2024 inclusive = 184 / 366 days * 12% * 1,000,000 = 60,327.87
const expectedHd2024Int = Math.round(((1000000 * 0.12 * (184 / 366)) + Number.EPSILON) * 100) / 100;
const expectedHd2025Int = Math.round(((1180000 - 1000000 - expectedHd2024Int) + Number.EPSILON) * 100) / 100;
const hd2023 = hdBs.find(b => b.year === 2023)!;
const hd2024 = hdBs.find(b => b.year === 2024)!;
const hd2025 = hdBs.find(b => b.year === 2025)!;
const hd2030 = hdBs.find(b => b.year === 2030)!;

assert.equal(hd2023.longTermBorrowings, 0, '2023 (pre-disbursement) BS Long-Term Loan must be 0');
assert.equal(hdInc.find(i => i.year === 2023)!.financeCost, 0, '2023 (pre-disbursement) Finance Cost must be 0');
assert(Math.abs(hdInc.find(i => i.year === 2024)!.financeCost - expectedHd2024Int) < 0.05, `2024 Finance Cost must equal period interest ${expectedHd2024Int}, got ${hdInc.find(i => i.year === 2024)!.financeCost}`);
assert(Math.abs(hd2024.longTermBorrowings - (1000000 + expectedHd2024Int)) < 0.05, `2024 BS LT Loan must equal ${1000000 + expectedHd2024Int}, got ${hd2024.longTermBorrowings}`);
assert(Math.abs(hdInc.find(i => i.year === 2025)!.financeCost - expectedHd2025Int) < 0.05, `2025 Finance Cost must equal remaining period interest ${expectedHd2025Int}, got ${hdInc.find(i => i.year === 2025)!.financeCost}`);
assert.equal(hd2025.longTermBorrowings, 1180000, '2025 BS LT Loan must bridge cleanly to 1,180,000 before first 2026 installment');
assert.equal(hdBs.find(b => b.year === 2026)!.longTermBorrowings, 780000, '2026 BS LT Loan must equal 780,000');
assert.equal(hdBs.find(b => b.year === 2027)!.longTermBorrowings, 380000, '2027 BS LT Loan must equal 380,000');
assert.equal(hdBs.find(b => b.year === 2028)!.longTermBorrowings, 0, '2028 terminal repayment year LT Loan must be NIL (0)');
assert.equal(hd2030.longTermBorrowings, 0, 'Final projected year (2030) BS LT Loan must be NIL (0)');
assert(hdBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'All BS years in historical disbursement test must balance 0.00');
assert(hdCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'All CF years in historical disbursement test must reconcile');

// Previous & Projected format sync parity
assert.equal(hdPrev.find(p => p.year === 2024)!.longTermLoan, hd2024.longTermBorrowings, 'Previous Format 2024 Long Term Loan must sync with adjusted BS');
assert.equal(hdPrev.find(p => p.year === 2024)!.financialExp, hdInc.find(i => i.year === 2024)!.financeCost, 'Previous Format 2024 Financial Exp must sync with adjusted IS');
assert.equal(hdPrev.find(p => p.year === 2025)!.longTermLoan, 1180000, 'Previous Format 2025 Long Term Loan must sync to 1,180,000');
assert.equal(hdProj.find(p => p.year === 2030)!.longTermLoan, 0, 'Projected Format Final Year Long Term Loan must be NIL (0)');

// Loan Integration Report & Chartered Audit cleanly pass all checks
const hdReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: histDisbOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: histDisbCapRes.assumptions,
  parsedSchedule: histDisbCapSched,
  isScheduleImplemented: true,
});
assert.equal(hdReport.failCount, 0, `Loan integration 16-item checklist must have 0 failures, got: ${hdReport.checklist.filter(c => c.severity === 'fail').map(c => c.code + ':' + c.detail).join('; ')}`);
assert.equal(hdReport.finalZeroBalance.isZeroBalanced, true, 'Final zero-balance validation must pass');
const hdAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: histDisbOrdered,
  incomeStatements: hdInc,
  balanceSheets: hdBs,
  cashFlowStatements: hdCf,
  equityStatements: hdEq,
  fixedAssetsSchedule: hdFa,
  debtServiceCoverage: hdDscr,
  assumptions: histDisbCapRes.assumptions,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: histDisbCapSched,
  isScheduleImplemented: true,
  loanIntegrationReport: hdReport,
});
assert.equal(hdAudit.criticalCount, 0, `CA Audit must have 0 critical findings, got: ${hdAudit.findings.map(f => f.title).join('; ')}`);

// Export checks for Historical Disbursement & Final NIL
capturedWorkbooks.length = 0;
exportsMod.clearCapturedDocxExportsForTest();
exportsMod.exportPreviousFinancialsExcel({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdPrev, hdNotes, 's16_prev.xlsx');
exportsMod.exportProjectedFinancialsExcel({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdProj, 's16_proj.xlsx');
exportsMod.exportCompletePackageExcel({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdInc, hdBs, hdCf, hdEq, hdFa, hdNotes, 's16_complete.xlsx', hdDscr, undefined, undefined, undefined, histDisbCapSched, hdReport);
assert.equal(capturedWorkbooks.length, 3, 'Section 16 must generate all 3 Excel workbooks cleanly');
for (const { wb } of capturedWorkbooks) validateFormulaCells(wb);
await exportsMod.exportPreviousFinancialsWord({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdPrev, hdNotes, 's16_prev.docx');
await exportsMod.exportProjectedFinancialsWord({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdProj, 's16_proj.docx');
await exportsMod.exportCompletePackageWord({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdInc, hdBs, hdCf, hdEq, hdFa, hdNotes, 's16_complete.docx', hdDscr, undefined, undefined, undefined, histDisbCapSched, hdReport);
exportsMod.exportPreviousFinancialsPdf({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdPrev, hdNotes, 's16_prev.pdf');
exportsMod.exportProjectedFinancialsPdf({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdProj, 's16_proj.pdf');
exportsMod.exportCompletePackagePdf({ ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' }, hdInc, hdBs, hdCf, hdEq, hdFa, hdNotes, 's16_complete.pdf', hdDscr, undefined, undefined, undefined, histDisbCapSched, hdReport);

// (B) June 30 Fiscal Year-End Historical Mid-Year Disbursement (01/10/2023 inside FY 2024, 1st EMI 01/07/2024 inside FY 2025 -> NIL by 2026)
const juneFySchedText = [
  'Investment Made\t800000',
  'Interest Rate\t10.00%',
  'Disbursement Date\t01/10/2023',
  'First Installment Date\t01/07/2024',
  'Expiry Date\t01/07/2025',
  'Interval\tAnnually',
  'Event Type\tEMI Date\tInst. Principal\tInst. Profit\tTotal\tBalance',
  'Installment\t01/07/2024\t400000\t40000\t440000\t400000',
  'Installment\t01/07/2025\t400000\t40000\t440000\t0',
].join('\n');
const juneFySched = parserMod.parseRepaymentScheduleText(
  juneFySchedText,
  'June 30',
  [2023, 2024, 2025, 2026, 2027, 2028],
  'June30_Hist_Disb.txt'
);
const juneRes = engine.implementRepaymentScheduleIntoModel({
  schedule: juneFySched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028],
    projectedYearsCount: 3,
  },
  financialYearEnd: 'June 30',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const juneOrdered = [
  ...juneRes.assumptions.selectedHistoricalYears!.map(y => juneRes.historicalYearsStore[y]),
  ...juneRes.assumptions.selectedProjectedYears!.map(y => juneRes.customProjectedOverrides[y]),
];
const jFa = engine.calculateScheduleOfFixedAssets(juneOrdered);
const jInc = engine.calculateIncomeStatement(juneOrdered, jFa);
const jCf = engine.calculateCashFlowStatement(juneOrdered, jInc, jFa);
const jEq = engine.calculateEquityStatement(juneOrdered, jInc);
const jBs = engine.calculateBalanceSheet(juneOrdered, jEq, jFa, jCf, undefined, jInc);
// FY 2024 under June 30 is 2023-07-01 to 2024-06-30 (366 days). Active 2023-10-01 to 2024-06-30 = 274 days.
const expectedJune2024Int = Math.round(((800000 * 0.10 * (274 / 366)) + Number.EPSILON) * 100) / 100;
assert.equal(jBs.find(b => b.year === 2023)!.longTermBorrowings, 0, 'June 30 FY 2023 (pre-disb) LT Loan must be 0');
assert(Math.abs(jInc.find(i => i.year === 2024)!.financeCost - expectedJune2024Int) < 0.05, `June 30 FY 2024 period Finance Cost must match ${expectedJune2024Int}`);
assert.equal(jBs.find(b => b.year === 2024)!.longTermBorrowings, 800000, 'June 30 FY 2024 closing LT Loan must equal 800,000');
assert.equal(jBs.find(b => b.year === 2025)!.longTermBorrowings, 400000, 'June 30 FY 2025 closing LT Loan must equal 400,000');
assert.equal(jBs.find(b => b.year === 2026)!.longTermBorrowings, 0, 'June 30 FY 2026 closing LT Loan must settle to NIL (0)');
assert.equal(jBs[jBs.length - 1].longTermBorrowings, 0, 'June 30 final projected year LT Loan must remain NIL (0)');
assert(jBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every June 30 BS year must balance 0.00');
assert(jCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every June 30 CF year must reconcile');

// ============================================================================
// 17. AI-BASED LOAN ADJUSTMENT ENGINE (PREVIOUS & PROJECTED BS/IS + FINAL NIL)
// ============================================================================
const aiReqPayload = engine.buildAILoanAdjustmentRequestPayload({
  schedule: histDisbCapSched,
  allYearsInputs: histDisbOrdered,
  financialYearEnd: 'December 31',
  assumptions: histDisbCapRes.assumptions,
});
assert.equal(aiReqPayload.financialYearEnd, 'December 31', 'AI payload FY end must normalize to December 31');
assert.equal(aiReqPayload.applicableInterestRatePct, 12, 'AI payload rate must match schedule 12% rate');
assert.equal(aiReqPayload.modelYears[0].fyStartDateISO, '2023-01-01', 'AI payload must populate exact FY start ISO');
assert.equal(aiReqPayload.modelYears[0].fyEndDateISO, '2023-12-31', 'AI payload must populate exact FY end ISO');

// Simulated AI calculation plan mirroring exact server JSON schema for 2023..2030
const aiSimulatedPlan = {
  generatedAt: '2026-12-01T00:00:00.000Z',
  modelUsed: 'gemini-4-hydrogen',
  methodologySummary: 'AI calculated period-adjusted Long-Term Loan balances @ 12% p.a. from 01/07/2024 disbursement date through each December 31 reporting date, settling to NIL in FY 2030.',
  disbursementDateISO: '2024-07-01',
  reportingYearEnd: 'December 31',
  investmentAmount: 1180000,
  applicableInterestRatePct: 12,
  isFinalProjectedYearNil: true,
  years: [
    {
      year: 2023,
      isProjected: false,
      periodStartISO: '2023-01-01',
      periodEndISO: '2023-12-31',
      activeDays: 0,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 0,
      disbursementAdjustment: 0,
      periodInterestAccrued: 0,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 0,
      closingLongTermLoan: 0,
      financeCostAdjustment: 0,
      reasoning: 'Pre-disbursement period before 01/07/2024.',
    },
    {
      year: 2024,
      isProjected: false,
      periodStartISO: '2024-07-01',
      periodEndISO: '2024-12-31',
      activeDays: 184,
      fyTotalDays: 366,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 0,
      disbursementAdjustment: 1000000,
      periodInterestAccrued: expectedHd2024Int,
      capitalizedInterestAdjustment: expectedHd2024Int,
      scheduledPrincipalRepayment: 0,
      closingLongTermLoan: Math.round((1000000 + expectedHd2024Int) * 100) / 100,
      financeCostAdjustment: expectedHd2024Int,
      reasoning: '184/366 leap days accrued @ 12% from 2024-07-01 disbursement date.',
    },
    {
      year: 2025,
      isProjected: false,
      periodStartISO: '2025-01-01',
      periodEndISO: '2025-12-31',
      activeDays: 365,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: Math.round((1000000 + expectedHd2024Int) * 100) / 100,
      disbursementAdjustment: 0,
      periodInterestAccrued: expectedHd2025Int,
      capitalizedInterestAdjustment: expectedHd2025Int,
      scheduledPrincipalRepayment: 0,
      closingLongTermLoan: 1180000,
      financeCostAdjustment: expectedHd2025Int,
      reasoning: 'Full-year moratorium interest capitalization bridging to 1,180,000 amortized principal.',
    },
    {
      year: 2026,
      isProjected: true,
      periodStartISO: '2026-01-01',
      periodEndISO: '2026-12-31',
      activeDays: 365,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 1180000,
      disbursementAdjustment: 0,
      periodInterestAccrued: 70800,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 400000,
      closingLongTermLoan: 780000,
      financeCostAdjustment: 70800,
      reasoning: 'Scheduled FY 2026 principal repayment 400,000 & profit 70,800.',
    },
    {
      year: 2027,
      isProjected: true,
      periodStartISO: '2027-01-01',
      periodEndISO: '2027-12-31',
      activeDays: 365,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 780000,
      disbursementAdjustment: 0,
      periodInterestAccrued: 93600,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 400000,
      closingLongTermLoan: 380000,
      financeCostAdjustment: 93600,
      reasoning: 'Scheduled FY 2027 principal repayment 400,000 & profit 93,600.',
    },
    {
      year: 2028,
      isProjected: true,
      periodStartISO: '2028-01-01',
      periodEndISO: '2028-12-31',
      activeDays: 366,
      fyTotalDays: 366,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 380000,
      disbursementAdjustment: 0,
      periodInterestAccrued: 45600,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 380000,
      closingLongTermLoan: 0,
      financeCostAdjustment: 45600,
      reasoning: 'Final scheduled installment repays remaining 380,000.',
    },
    {
      year: 2029,
      isProjected: true,
      periodStartISO: '2029-01-01',
      periodEndISO: '2029-12-31',
      activeDays: 365,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 0,
      disbursementAdjustment: 0,
      periodInterestAccrued: 0,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 0,
      closingLongTermLoan: 0,
      financeCostAdjustment: 0,
      reasoning: 'Post-settlement zero balance.',
    },
    {
      year: 2030,
      isProjected: true,
      periodStartISO: '2030-01-01',
      periodEndISO: '2030-12-31',
      activeDays: 365,
      fyTotalDays: 365,
      applicableInterestRatePct: 12,
      openingLongTermLoan: 0,
      disbursementAdjustment: 0,
      periodInterestAccrued: 0,
      capitalizedInterestAdjustment: 0,
      scheduledPrincipalRepayment: 0,
      closingLongTermLoan: 0,
      financeCostAdjustment: 0,
      reasoning: 'Final projected year strictly NIL (0).',
    },
  ],
};

const aiAppliedRes = engine.applyAIBasedLoanAdjustmentToModel({
  aiPlan: aiSimulatedPlan,
  schedule: histDisbCapSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028, 2029, 2030],
    projectedYearsCount: 5,
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});

const aiOrdered = [
  ...aiAppliedRes.assumptions.selectedHistoricalYears!.map(y => aiAppliedRes.historicalYearsStore[y]),
  ...aiAppliedRes.assumptions.selectedProjectedYears!.map(y => aiAppliedRes.customProjectedOverrides[y]),
];
const aiFa = engine.calculateScheduleOfFixedAssets(aiOrdered);
const aiInc = engine.calculateIncomeStatement(aiOrdered, aiFa);
const aiCf = engine.calculateCashFlowStatement(aiOrdered, aiInc, aiFa);
const aiEq = engine.calculateEquityStatement(aiOrdered, aiInc);
const aiBs = engine.calculateBalanceSheet(aiOrdered, aiEq, aiFa, aiCf, undefined, aiInc);
const aiPrevFmt = engine.buildPreviousFormatData(aiOrdered, aiInc, aiBs, aiCf, aiEq, aiFa, undefined, 'December 31');
const aiProjFmt = engine.buildProjectedFormatData(aiOrdered, aiInc, aiBs, aiCf, aiEq, aiFa, undefined, 'December 31');

assert.equal(aiBs.find(b => b.year === 2024)!.longTermBorrowings, Math.round((1000000 + expectedHd2024Int) * 100) / 100, 'AI 2024 BS Long-Term Loan must match adjusted balance');
assert.equal(aiInc.find(i => i.year === 2024)!.financeCost, expectedHd2024Int, 'AI 2024 IS Finance Cost must match adjusted interest');
assert.equal(aiBs.find(b => b.year === 2025)!.longTermBorrowings, 1180000, 'AI 2025 BS Long-Term Loan must match 1,180,000');
assert.equal(aiInc.find(i => i.year === 2025)!.financeCost, expectedHd2025Int, 'AI 2025 IS Finance Cost must match 2025 interest');
assert.equal(aiBs.find(b => b.year === 2026)!.longTermBorrowings, 780000, 'AI 2026 BS Long-Term Loan must match 780,000');
assert.equal(aiBs.find(b => b.year === 2030)!.longTermBorrowings, 0, 'AI final projected year BS Long-Term Loan must strictly be NIL (0)');
assert.equal(aiPrevFmt.find(p => p.year === 2024)!.longTermLoan, aiBs.find(b => b.year === 2024)!.longTermBorrowings, 'AI Previous Format 2024 LT Loan must match BS');
assert.equal(aiPrevFmt.find(p => p.year === 2024)!.financialExp, expectedHd2024Int, 'AI Previous Format 2024 Finance Cost must match IS');
assert.equal(aiProjFmt.find(p => p.year === 2030)!.longTermLoan, 0, 'AI Projected Format final year LT Loan must be NIL (0)');
assert(aiBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every BS year under AI-Based Loan Adjustment must balance 0.00');
assert(aiCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every CF year under AI-Based Loan Adjustment must reconcile');

const aiReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: aiOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: aiAppliedRes.assumptions,
  parsedSchedule: histDisbCapSched,
  isScheduleImplemented: true,
});
assert.equal(aiReport.failCount, 0, `AI Loan integration checklist must pass with 0 fails, got: ${aiReport.checklist.filter(c => c.severity === 'fail').map(c => c.code + ':' + c.detail).join('; ')}`);

// ============================================================================
// 18. PERFORMANCE OPTIMIZATION PARITY CHECKS (PRECOMPUTED REUSE & ENGINE CONSISTENCY)
// ============================================================================
const aiReportPrecomputed = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: aiOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: aiAppliedRes.assumptions,
  parsedSchedule: histDisbCapSched,
  isScheduleImplemented: true,
  precomputedStatements: {
    fixedAssetsSchedule: aiFa,
    incomeStatements: aiInc,
    cashFlowStatements: aiCf,
    equityStatements: aiEq,
    balanceSheets: aiBs,
  },
});
assert.deepStrictEqual(
  aiReportPrecomputed,
  aiReport,
  'computeComprehensiveLoanIntegration with precomputedStatements must be 100% identical to uncached computation'
);

// ============================================================================
// 19. DETERMINISTIC IFRS 9 LOAN ADJUSTMENT & BACKUP AI VALIDATION GUARD
// ============================================================================
const detLoanMod = await import('./src/services/deterministicLoanAdjustment');

const detHistInvAmt =
  aiReqPayload.schedule.rescheduledPrincipal ??
  aiReqPayload.schedule.investmentMade ??
  aiReqPayload.schedule.grandTotalPrincipal;
const detHistPlan = detLoanMod.computeDeterministicLoanAdjustmentYears({
  financialYearEnd: aiReqPayload.financialYearEnd,
  applicableInterestRatePct: aiReqPayload.applicableInterestRatePct,
  investmentAmount: detHistInvAmt,
  openingOutstandingPrincipal: aiReqPayload.schedule.openingOutstandingPrincipal ?? detHistInvAmt,
  originalLoanAmount: aiReqPayload.schedule.originalLoanAmount ?? 0,
  disbursementDateRaw: aiReqPayload.schedule.disbursementDate ?? aiReqPayload.schedule.effectiveDateISO,
  effectiveDateISO: aiReqPayload.schedule.effectiveDateISO,
  grandTotalPrincipal: aiReqPayload.schedule.grandTotalPrincipal,
  grandTotalProfit: aiReqPayload.schedule.grandTotalProfit,
  annualSummaries: aiReqPayload.schedule.annualSummaries,
  modelYears: aiReqPayload.modelYears,
});

assert.equal(detHistPlan.isFinalProjectedYearNil, true, 'Deterministic historical disbursement plan must settle final projected year to NIL');
assert.equal(detHistPlan.years.find(y => y.year === 2023)!.closingLongTermLoan, 0, 'Pre-disbursement FY 2023 must be 0');
assert.equal(
  detHistPlan.years.find(y => y.year === 2024)!.activeDays,
  184,
  'FY 2024 active days from 2024-07-01 to 2024-12-31 must equal 184'
);
assert.equal(
  detHistPlan.years.find(y => y.year === 2024)!.fyTotalDays,
  366,
  'FY 2024 leap year total days must equal 366'
);
assert(
  Math.abs(detHistPlan.years.find(y => y.year === 2024)!.financeCostAdjustment - expectedHd2024Int) < 0.05,
  `Deterministic 2024 Finance Cost (${detHistPlan.years.find(y => y.year === 2024)!.financeCostAdjustment}) must match 184/366 day-count (${expectedHd2024Int})`
);
assert.equal(
  detHistPlan.years.find(y => y.year === 2025)!.closingLongTermLoan,
  1180000,
  'Deterministic 2025 closing LT loan must bridge cleanly to 1,180,000'
);
assert.equal(
  detHistPlan.years.find(y => y.year === 2026)!.closingLongTermLoan,
  780000,
  'Deterministic 2026 closing LT loan must reflect 400,000 scheduled repayment'
);
assert.equal(
  detHistPlan.years.find(y => y.year === 2030)!.closingLongTermLoan,
  0,
  'Deterministic final projected FY 2030 LT loan must strictly equal 0 (NIL)'
);

// Check ABABIL Future Rescheduling Schedule through deterministic engine
const ababilReqPayload = engine.buildAILoanAdjustmentRequestPayload({
  schedule: ababilSched,
  allYearsInputs: ababilOrdered,
  financialYearEnd: 'December 31',
  assumptions: ababilResult.assumptions,
});
const detAbInvAmt =
  ababilReqPayload.schedule.rescheduledPrincipal ??
  ababilReqPayload.schedule.investmentMade ??
  ababilReqPayload.schedule.grandTotalPrincipal;
const detAbabilPlan = detLoanMod.computeDeterministicLoanAdjustmentYears({
  financialYearEnd: ababilReqPayload.financialYearEnd,
  applicableInterestRatePct: ababilReqPayload.applicableInterestRatePct,
  investmentAmount: detAbInvAmt,
  openingOutstandingPrincipal: ababilReqPayload.schedule.openingOutstandingPrincipal ?? detAbInvAmt,
  originalLoanAmount: ababilReqPayload.schedule.originalLoanAmount ?? 0,
  disbursementDateRaw: ababilReqPayload.schedule.disbursementDate ?? ababilReqPayload.schedule.effectiveDateISO,
  effectiveDateISO: ababilReqPayload.schedule.effectiveDateISO,
  grandTotalPrincipal: ababilReqPayload.schedule.grandTotalPrincipal,
  grandTotalProfit: ababilReqPayload.schedule.grandTotalProfit,
  annualSummaries: ababilReqPayload.schedule.annualSummaries,
  modelYears: ababilReqPayload.modelYears,
});
assert.equal(detAbabilPlan.isFinalProjectedYearNil, true, 'Deterministic ABABIL plan must settle final projected year to NIL');
assert.equal(
  detAbabilPlan.years[detAbabilPlan.years.length - 1].closingLongTermLoan,
  0,
  'Deterministic ABABIL final projected year closing LT loan must equal 0'
);
for (let i = 1; i < detAbabilPlan.years.length; i++) {
  assert(
    Math.abs(detAbabilPlan.years[i].openingLongTermLoan - detAbabilPlan.years[i - 1].closingLongTermLoan) < 0.02,
    `Continuous roll-forward violated at FY ${detAbabilPlan.years[i].year}`
  );
}

// Strict Backup Validation Guard: must REJECT incomplete or corrupted AI responses
const incompleteBackup = detLoanMod.reconcileAndValidateAIPlanYears({
  aiPayload: {
    methodologySummary: 'Incomplete backup response missing years.',
    years: detHistPlan.years.slice(0, 3),
  },
  deterministicPlan: detHistPlan,
  modelYears: aiReqPayload.modelYears,
  annualSummaries: aiReqPayload.schedule.annualSummaries,
  applicableInterestRatePct: aiReqPayload.applicableInterestRatePct,
});
assert.equal(incompleteBackup.valid, false, 'reconcileAndValidateAIPlanYears must REJECT incomplete backup output missing years');
assert((incompleteBackup.rejectionReason || '').includes('omitted'), 'Rejection reason must report omitted financial years');

const corruptBackup = detLoanMod.reconcileAndValidateAIPlanYears({
  aiPayload: {
    methodologySummary: 'Corrupt negative figures from model.',
    years: detHistPlan.years.map((y, idx) => (idx === 2 ? { ...y, closingLongTermLoan: -500 } : y)),
  },
  deterministicPlan: detHistPlan,
  modelYears: aiReqPayload.modelYears,
  annualSummaries: aiReqPayload.schedule.annualSummaries,
  applicableInterestRatePct: aiReqPayload.applicableInterestRatePct,
});
assert.equal(corruptBackup.valid, false, 'reconcileAndValidateAIPlanYears must REJECT negative/corrupt numeric fields');

// Valid backup model response with drifted numbers must be anchored deterministically and verified clean
const driftedBackup = detLoanMod.reconcileAndValidateAIPlanYears({
  aiPayload: {
    methodologySummary: 'Backup model verified schedule timeline and day-count proration.',
    years: detHistPlan.years.map((y, idx) =>
      idx === 3 ? { ...y, scheduledPrincipalRepayment: 100000, closingLongTermLoan: 1080000 } : y
    ),
  },
  deterministicPlan: detHistPlan,
  modelYears: aiReqPayload.modelYears,
  annualSummaries: aiReqPayload.schedule.annualSummaries,
  applicableInterestRatePct: aiReqPayload.applicableInterestRatePct,
});
assert.equal(driftedBackup.valid, true, 'Complete backup output must reconcile cleanly');
assert(driftedBackup.warnings.length > 0, 'Variance warning must be recorded when AI principal deviated from schedule');
assert.equal(
  driftedBackup.years.find(y => y.year === 2026)!.closingLongTermLoan,
  780000,
  'Reconciled plan must anchor exact deterministic schedule balance (780,000)'
);
assert.equal(
  driftedBackup.years[driftedBackup.years.length - 1].closingLongTermLoan,
  0,
  'Reconciled final projected year must strictly settle to NIL (0)'
);

const reconciledApplyRes = engine.applyAIBasedLoanAdjustmentToModel({
  aiPlan: {
    generatedAt: '2026-12-01T00:00:00.000Z',
    modelUsed: 'gemini-3.1-flash-lite',
    fallbackUsed: true,
    attemptsCount: 3,
    deterministicVerified: true,
    validationWarnings: driftedBackup.warnings,
    methodologySummary: driftedBackup.methodologySummary,
    disbursementDateISO: detHistPlan.disbursementDateISO,
    reportingYearEnd: detHistPlan.reportingYearEnd,
    investmentAmount: detHistPlan.investmentAmount,
    applicableInterestRatePct: detHistPlan.applicableInterestRatePct,
    isFinalProjectedYearNil: true,
    years: driftedBackup.years,
  },
  schedule: histDisbCapSched,
  historicalYearsStore: Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, h])),
  customProjectedOverrides: {},
  assumptions: {
    ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
    selectedProjectedYears: [2026, 2027, 2028, 2029, 2030],
    projectedYearsCount: 5,
  },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const recOrdered = [
  ...reconciledApplyRes.assumptions.selectedHistoricalYears!.map(y => reconciledApplyRes.historicalYearsStore[y]),
  ...reconciledApplyRes.assumptions.selectedProjectedYears!.map(y => reconciledApplyRes.customProjectedOverrides[y]),
];
const recFa = engine.calculateScheduleOfFixedAssets(recOrdered);
const recInc = engine.calculateIncomeStatement(recOrdered, recFa);
const recCf = engine.calculateCashFlowStatement(recOrdered, recInc, recFa);
const recEq = engine.calculateEquityStatement(recOrdered, recInc);
const recBs = engine.calculateBalanceSheet(recOrdered, recEq, recFa, recCf, undefined, recInc);
assert(recBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every BS year from reconciled backup model plan must balance 0.00');
assert(recCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every CF year from reconciled backup model plan must reconcile');
assert.equal(recBs[recBs.length - 1].longTermBorrowings, 0, 'Backup model reconciled final projected BS LT Loan must equal 0 (NIL)');

// ============================================================================
// 20. REPAYMENT SCHEDULE UPLOAD, VALIDATION, REPLACEMENT & SYNCHRONIZATION
// ============================================================================
const nodeFs = await import('node:fs');
const nodePath = await import('node:path');

// (A) Parse real client PDF uploaded through File pipeline
const clientPdfPath = nodePath.resolve('public/assets/aistudio/Repayment_Schedule_2d74eaaf.pdf');
const clientPdfBuf = nodeFs.readFileSync(clientPdfPath);
const clientPdfFile = new File([clientPdfBuf], 'Uploaded_Client_Repayment.pdf', { type: 'application/pdf' });
const parsedUploadedPdf = await parserMod.parseUploadedRepaymentSchedule(
  clientPdfFile,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032]
);
assert.equal(parsedUploadedPdf.isValid, true, 'Uploaded client PDF schedule must parse validly');
assert.equal(parsedUploadedPdf.metadata.sourceFileName, 'Uploaded_Client_Repayment.pdf', 'Parsed PDF metadata must reflect exact uploaded filename');
assert.equal(parsedUploadedPdf.metadata.isDefaultAttachedSchedule, false, 'Uploaded PDF must be flagged as user-uploaded, not default attached reference');
assert.equal(parsedUploadedPdf.rows.length, 61, `Uploaded client PDF must extract 61 rows, got ${parsedUploadedPdf.rows.length}`);
assert(Math.abs(parsedUploadedPdf.grandTotalPrincipal - 2430778.97) < 0.05, `Uploaded PDF principal total mismatch: ${parsedUploadedPdf.grandTotalPrincipal}`);

// (B) Excel (.xlsx) date serial vs numeric Principal [20000..90000] + multi-sheet metadata
const serialTestWb = xlsxCjs.utils.book_new();
const serialTestMetaSheet = xlsxCjs.utils.aoa_to_sheet([
  ['Facility Summary'],
  ['Loan Amount', 100000],
  ['Interest Rate', '10.00%'],
  ['Disbursement Date', 46023],
]);
serialTestMetaSheet['B4'].z = 'dd/mm/yyyy';
const serialTestSchedSheet = xlsxCjs.utils.aoa_to_sheet([
  ['Period', 'Payment Date', 'Principal Amount', 'Interest Paid', 'Total Instalment', 'Ending Balance'],
  [1, 46023, 46023, 5000, 51023, 53977], // Principal 46023 MUST stay number 46023 while Payment Date 46023 -> 01/01/2026!
  [2, 46388, 53977, 5397.7, 59374.7, 0], // Unformatted Excel serial 46388 in Payment Date -> 01/01/2027!
]);
serialTestSchedSheet['B2'].z = 'dd/mm/yyyy';
xlsxCjs.utils.book_append_sheet(serialTestWb, serialTestMetaSheet, 'Summary');
xlsxCjs.utils.book_append_sheet(serialTestWb, serialTestSchedSheet, 'Schedule');
const serialTestBuf = xlsxCjs.write(serialTestWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
const serialTestFile = new File([serialTestBuf], 'Serial_Principal_Guard.xlsx', {
  type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});
const serialParsed = await parserMod.parseUploadedRepaymentSchedule(
  serialTestFile,
  'December 31',
  [2025, 2026, 2027, 2028]
);
assert.equal(serialParsed.isValid, true, 'Serial guard Excel upload must parse validly');
assert.equal(serialParsed.rows.length, 2, 'Serial guard Excel must parse 2 rows');
assert.equal(serialParsed.rows[0].emiDateISO, '2026-01-01', 'Excel date serial 46023 must decode to 2026-01-01 without UTC drift');
assert.equal(serialParsed.rows[1].emiDateISO, '2027-01-01', 'Unformatted Excel date serial 46388 in date column must decode to 2027-01-01');
assert.equal(serialParsed.rows[0].instPrincipal, 46023, 'Numeric principal 46023 in Principal Amount column must remain 46023, never decoded as date');
assert.equal(serialParsed.grandTotalPrincipal, 100000, 'Grand total principal must equal 100,000');

// (C) Custom multi-year Excel schedule (5,000,000 @ 11.5%, 2026-2029) & invalid upload rejection
const customWb = xlsxCjs.utils.book_new();
const customSummarySheet = xlsxCjs.utils.aoa_to_sheet([
  ['Custom Corporate Term Loan Schedule'],
  ['Facility Name', 'Summit Expansion Term Loan'],
  ['Loan Amount', 5000000],
  ['Interest Rate', '11.50%'],
  ['Interval', 'Annually'],
  ['Sanction Date', 46023],
]);
customSummarySheet['B6'].z = 'dd/mm/yyyy';
const customRowsSheet = xlsxCjs.utils.aoa_to_sheet([
  ['No.', 'Payment Date', 'Principal Amount', 'Interest Paid', 'Total Instalment', 'Ending Balance'],
  ['Installment 1', '01/07/2026', 1000000, 287500, 1287500, 4000000],
  ['Installment 2', '01/07/2027', 1200000, 460000, 1660000, 2800000],
  ['Installment 3', '01/07/2028', 1400000, 322000, 1722000, 1400000],
  ['Installment 4', '01/07/2029', 1400000, 161000, 1561000, 0],
]);
xlsxCjs.utils.book_append_sheet(customWb, customSummarySheet, 'Terms');
xlsxCjs.utils.book_append_sheet(customWb, customRowsSheet, 'Repayments');
const customXlsxBuf = xlsxCjs.write(customWb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
const customXlsxFile = new File([customXlsxBuf], 'Custom_Bank_Facility_2026_2029.xlsx', {
  type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
});
const customParsed = await parserMod.parseUploadedRepaymentSchedule(
  customXlsxFile,
  'December 31',
  [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030]
);
assert.equal(customParsed.isValid, true, 'Custom multi-year Excel schedule must parse validly');
assert.equal(customParsed.metadata.sourceFileName, 'Custom_Bank_Facility_2026_2029.xlsx', 'Custom filename must be preserved');
assert.equal(customParsed.metadata.investmentMade, 5000000, 'Loan Amount from summary sheet must merge into metadata');
assert.equal(customParsed.metadata.annualProfitRatePct, 11.5, 'Interest rate 11.50% from summary sheet must merge into metadata');
assert.equal(customParsed.metadata.effectiveDateISO, '2026-01-01', 'Sanction Date 46023 must resolve to 2026-01-01');
assert.equal(customParsed.grandTotalPrincipal, 5000000, 'Custom schedule principal total must equal 5,000,000');
assert.equal(customParsed.grandTotalProfit, 1230500, 'Custom schedule profit total must equal 1,230,500');
assert(!/ABABIL/i.test(customParsed.metadata.preparedByNote || ''), 'Custom uploaded schedule must never default preparedByNote to ABABIL');

// Reject empty & invalid uploads cleanly with clear errors
await assert.rejects(
  () => parserMod.parseUploadedRepaymentSchedule(new File([], 'Empty.xlsx'), 'December 31', [2026]),
  /empty/i,
  'Empty file must reject cleanly instead of falling back to built-in schedule'
);
await assert.rejects(
  () =>
    parserMod.parseUploadedRepaymentSchedule(
      new File(['This file contains no table or numbers whatsoever.'], 'Invalid_Notes.txt', { type: 'text/plain' }),
      'December 31',
      [2026]
    ),
  /no recognizable|could not be parsed|installment/i,
  'Unparseable upload must reject with descriptive error instead of silently returning default schedule'
);

// Custom CSV upload validation
const csvContent = 'Event Type,EMI Date,Inst. Principal,Inst. Profit,Total,Balance\nInstallment,15/06/2026,250000,25000,275000,0\n';
const csvParsed = await parserMod.parseUploadedRepaymentSchedule(
  new File([csvContent], 'Simple_CSV_Loan.csv', { type: 'text/csv' }),
  'December 31',
  [2025, 2026, 2027]
);
assert.equal(csvParsed.isValid, true, 'CSV schedule must parse validly');
assert.equal(csvParsed.metadata.sourceFileName, 'Simple_CSV_Loan.csv', 'CSV source filename must be retained');
assert.equal(csvParsed.grandTotalPrincipal, 250000, 'CSV principal total must match 250,000');

// (D) Full Schedule Replacement Lifecycle: ABABIL (with dirty overrides) -> Custom Uploaded 5M Schedule -> AI Adjustment -> All Exports
const preBaselineHist = Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(h => [h.year, { ...h }]));
const preBaselineAssumptions = {
  ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  selectedHistoricalYears: [2023, 2024, 2025],
  historicalYearsCount: 3,
  selectedProjectedYears: [2026, 2027, 2028, 2029, 2030],
  projectedYearsCount: 5,
};

// First implement ABABIL with dirty overrides (simulating initial default load + user tweak)
const step1Ababil = engine.implementRepaymentScheduleIntoModel({
  schedule: ababilSched,
  historicalYearsStore: preBaselineHist,
  customProjectedOverrides: {},
  assumptions: preBaselineAssumptions,
  verificationOverrides: { applicableInterestRatePct: 16.5 },
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
assert(step1Ababil.assumptions.selectedProjectedYears!.includes(2032), 'Step 1 ABABIL includes 2032');

// Replace with custom uploaded 5,000,000 @ 11.5% schedule starting cleanly from pre-schedule baseline and cleared overrides ({})
const step2Custom = engine.implementRepaymentScheduleIntoModel({
  schedule: customParsed,
  historicalYearsStore: preBaselineHist,
  customProjectedOverrides: {},
  assumptions: preBaselineAssumptions,
  verificationOverrides: {},
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
assert.deepStrictEqual(
  step2Custom.assumptions.selectedProjectedYears,
  [2026, 2027, 2028, 2029, 2030],
  'Replacing ABABIL with 2026-2029 schedule must restore [2026..2030] and drop stale ABABIL 2031-2032 years'
);
assert.equal(step2Custom.assumptions.loanInterestRatePct, 11.5, 'Model interest rate must switch to uploaded 11.5% rather than stale 16.5%');
assert.equal(step2Custom.customProjectedOverrides[2026].longTermBorrowings, 4000000, '2026 LT Loan must equal 5,000,000 - 1,000,000 = 4,000,000');
assert.equal(step2Custom.customProjectedOverrides[2029].longTermBorrowings, 0, '2029 final custom installment must settle LT Loan to 0');

// Run AI Loan Adjustment payload & deterministic verification strictly on replaced schedule
const customAiPayload = engine.buildAILoanAdjustmentRequestPayload({
  schedule: customParsed,
  allYearsInputs: [
    ...step2Custom.assumptions.selectedHistoricalYears!.map(y => step2Custom.historicalYearsStore[y]),
    ...step2Custom.assumptions.selectedProjectedYears!.map(y => step2Custom.customProjectedOverrides[y]),
  ],
  financialYearEnd: 'December 31',
  assumptions: step2Custom.assumptions,
});
assert.equal(customAiPayload.applicableInterestRatePct, 11.5, 'AI payload must receive uploaded 11.5% rate');
assert.equal(customAiPayload.schedule.sourceFileName, 'Custom_Bank_Facility_2026_2029.xlsx', 'AI payload must reference uploaded filename');
const customDetPlan = detLoanMod.computeDeterministicLoanAdjustmentYears({
  financialYearEnd: customAiPayload.financialYearEnd,
  applicableInterestRatePct: customAiPayload.applicableInterestRatePct,
  investmentAmount: customAiPayload.schedule.investmentMade ?? customAiPayload.schedule.grandTotalPrincipal,
  openingOutstandingPrincipal: customAiPayload.schedule.openingOutstandingPrincipal ?? 5000000,
  originalLoanAmount: customAiPayload.schedule.originalLoanAmount ?? 0,
  disbursementDateRaw: customAiPayload.schedule.disbursementDate ?? customAiPayload.schedule.effectiveDateISO,
  effectiveDateISO: customAiPayload.schedule.effectiveDateISO,
  grandTotalPrincipal: customAiPayload.schedule.grandTotalPrincipal,
  grandTotalProfit: customAiPayload.schedule.grandTotalProfit,
  annualSummaries: customAiPayload.schedule.annualSummaries,
  modelYears: customAiPayload.modelYears,
});
assert.equal(customDetPlan.isFinalProjectedYearNil, true, 'Custom AI plan must settle final year 2030 to NIL');
const customAiApply = engine.applyAIBasedLoanAdjustmentToModel({
  aiPlan: {
    generatedAt: '2026-12-01T00:00:00.000Z',
    modelUsed: 'gemini-3.1-pro',
    fallbackUsed: false,
    attemptsCount: 1,
    deterministicVerified: true,
    validationWarnings: [],
    methodologySummary: 'Applied custom uploaded 5M schedule.',
    disbursementDateISO: customDetPlan.disbursementDateISO,
    reportingYearEnd: customDetPlan.reportingYearEnd,
    investmentAmount: customDetPlan.investmentAmount,
    applicableInterestRatePct: 11.5,
    isFinalProjectedYearNil: true,
    years: customDetPlan.years,
  },
  schedule: customParsed,
  historicalYearsStore: preBaselineHist,
  customProjectedOverrides: step2Custom.customProjectedOverrides,
  assumptions: step2Custom.assumptions,
  financialYearEnd: 'December 31',
  autoIncludeScheduleYears: true,
  alignHistoricalScale: true,
});
const customOrdered = [
  ...customAiApply.assumptions.selectedHistoricalYears!.map(y => customAiApply.historicalYearsStore[y]),
  ...customAiApply.assumptions.selectedProjectedYears!.map(y => customAiApply.customProjectedOverrides[y]),
];
const customFa = engine.calculateScheduleOfFixedAssets(customOrdered);
const customInc = engine.calculateIncomeStatement(customOrdered, customFa);
const customCf = engine.calculateCashFlowStatement(customOrdered, customInc, customFa);
const customEq = engine.calculateEquityStatement(customOrdered, customInc);
const customBs = engine.calculateBalanceSheet(customOrdered, customEq, customFa, customCf, undefined, customInc);
const customNotes = engine.generateNotesToFinancialStatements(
  { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  customOrdered.map(y => y.year),
  customInc,
  customBs,
  customCf,
  customFa
);
const customPrevFmt = engine.buildPreviousFormatData(customOrdered, customInc, customBs, customCf, customEq, customFa, undefined, 'December 31');
const customProjFmt = engine.buildProjectedFormatData(customOrdered, customInc, customBs, customCf, customEq, customFa, undefined, 'December 31');
const customDscr = engine.calculateDebtServiceCoverage(customOrdered, customInc, customBs, customCf, customParsed);
const customLoanReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: customOrdered,
  companyProfile: { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'December 31' },
  assumptions: customAiApply.assumptions,
  parsedSchedule: customParsed,
  isScheduleImplemented: true,
  verificationOverrides: { verifiedRescheduledPrincipalOverride: 5000000 },
});

assert(customBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'Every BS year after replacement + AI adjustment must balance 0.00');
assert(customCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'Every CF year after replacement + AI adjustment must reconcile');
assert.equal(customBs[customBs.length - 1].longTermBorrowings, 0, 'Final projected BS LT Loan must be NIL');
assert.equal(
  customLoanReport.failCount,
  0,
  `Loan integration report must have 0 fails after replacement, got: ${customLoanReport.checklist.filter(c => c.severity === 'fail').map(c => `${c.code}:${c.detail}`).join('; ')}`
);

// Verify all Excel, Word, and PDF exports reflect ONLY the custom uploaded schedule (zero ABABIL contamination)
capturedWorkbooks.length = 0;
exportsMod.clearCapturedDocxExportsForTest();
exportsMod.exportRepaymentScheduleExcel(engine.INITIAL_COMPANY_PROFILE, customParsed, customDscr, 'custom_sched.xlsx', customLoanReport);
exportsMod.exportCompletePackageExcel(
  engine.INITIAL_COMPANY_PROFILE,
  customInc,
  customBs,
  customCf,
  customEq,
  customFa,
  customNotes,
  'custom_complete.xlsx',
  customDscr,
  undefined,
  customParsed,
  customLoanReport
);
exportsMod.exportPreviousFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, customPrevFmt, customNotes, 'custom_prev.xlsx');
exportsMod.exportProjectedFinancialsExcel(engine.INITIAL_COMPANY_PROFILE, customProjFmt, 'custom_proj.xlsx');

assert.equal(capturedWorkbooks.length, 4, 'Expected 4 custom schedule Excel workbooks');
for (const { filename, wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const csv = xlsxCjs.utils.sheet_to_csv(ws);
    assert(!/Prepared By\s*:\s*ABABIL/i.test(csv), `${filename}!${sheetName} must not emit hardcoded ABABIL attribution`);
    assert(!csv.includes('2430778.97'), `${filename}!${sheetName} must not leak stale ABABIL principal 2430778.97`);
  }
}
const customSchedSheetCsv = xlsxCjs.utils.sheet_to_csv(capturedWorkbooks[0].wb.Sheets['1. Repayment Schedule']);
assert(customSchedSheetCsv.includes('Custom_Bank_Facility_2026_2029.xlsx'), 'Exported schedule Excel must cite active uploaded filename');
assert(/5,?000,?000/.test(customSchedSheetCsv), 'Exported schedule Excel must include uploaded 5,000,000 loan amount');

await exportsMod.exportRepaymentScheduleWord(engine.INITIAL_COMPANY_PROFILE, customParsed, customDscr, 'custom_sched.docx', customLoanReport);
await exportsMod.exportCompletePackageWord(
  engine.INITIAL_COMPANY_PROFILE,
  customInc,
  customBs,
  customCf,
  customEq,
  customFa,
  customNotes,
  'custom_complete.docx',
  customDscr,
  undefined,
  customParsed,
  customLoanReport
);
const customDocx = exportsMod.getCapturedDocxExportsForTest();
assert.equal(customDocx.length, 2, 'Expected 2 custom Word exports');
assert(customDocx.every(d => d.size > 5000), 'Custom Word documents must be non-empty');

exportsMod.exportRepaymentSchedulePdf(engine.INITIAL_COMPANY_PROFILE, customParsed, customDscr, 'custom_sched.pdf', customLoanReport);
exportsMod.exportCompletePackagePdf(
  engine.INITIAL_COMPANY_PROFILE,
  customInc,
  customBs,
  customCf,
  customEq,
  customFa,
  customNotes,
  'custom_complete.pdf',
  customDscr,
  undefined,
  customParsed,
  customLoanReport
);

pdfHookActive = false;
xlsxCjs.writeFile = origWriteFile;

// ============================================================================
// 22. FINANCIAL YEAR-END (JUNE 30 & DECEMBER 31) BOUNDARY ENFORCEMENT & SWITCHING
// ============================================================================
// A. Strict boundary assignment for June 30 vs December 31 (including ISO timestamps)
assert.equal(engine.findFinancialYearForDate('2025-06-30', 'June 30'), 2025, '2025-06-30 belongs to FY 2025 under June 30');
assert.equal(engine.findFinancialYearForDate('2025-07-01', 'June 30'), 2026, '2025-07-01 belongs to FY 2026 under June 30');
assert.equal(engine.findFinancialYearForDate('2025-06-30T23:59:59Z', 'June 30'), 2025, 'Timestamped 2025-06-30 belongs to FY 2025 under June 30');
assert.equal(engine.findFinancialYearForDate('2025-07-01T00:00:00Z', 'June 30'), 2026, 'Timestamped 2025-07-01 belongs to FY 2026 under June 30');
assert.equal(engine.findFinancialYearForDate('2025-01-01', 'December 31'), 2025, '2025-01-01 belongs to FY 2025 under December 31');
assert.equal(engine.findFinancialYearForDate('2025-12-31', 'December 31'), 2025, '2025-12-31 belongs to FY 2025 under December 31');

assert.equal(parserMod.getFinancialYearForDate('2025-06-30T12:00:00Z', 'June 30'), 2025, 'Parser must assign timestamped June 30 to FY 2025');
assert.equal(parserMod.getFinancialYearForDate('2025-07-01T08:00:00Z', 'June 30'), 2026, 'Parser must assign timestamped July 1 to FY 2026');

// B. Period boundary table test across June 30 and December 31 cutoff dates
const fyBoundaryCsv = [
  'Disbursement Date,01/01/2025,Investment Made,1000000',
  'Event Type,EMI Date,Inst. Principal,Inst. Profit,Balance,Total',
  'Disbursement,01/01/2025,0,0,1000000,0',
  'Repayment 1,30/06/2025,100000,45000,900000,145000',
  'Repayment 2,01/07/2025,150000,40000,750000,190000',
  'Repayment 3,31/12/2025,200000,35000,550000,235000',
  'Repayment 4,30/06/2026,250000,25000,300000,275000',
  'Repayment 5,15/10/2026,300000,15000,0,315000',
].join('\n');

const boundaryJuneSched = parserMod.parseRepaymentScheduleText(fyBoundaryCsv, 'June 30', [2024, 2025, 2026], 'BoundaryTest.csv');
assert.equal(boundaryJuneSched.financialYearEnd, 'June 30', 'Parsed schedule records normalized June 30 FY end');
const j2025 = boundaryJuneSched.annualSummaries.find(s => s.financialYear === 2025)!;
const j2026 = boundaryJuneSched.annualSummaries.find(s => s.financialYear === 2026)!;
const j2027 = boundaryJuneSched.annualSummaries.find(s => s.financialYear === 2027)!;
assert.equal(j2025.fyStartDateISO, '2024-07-01', 'June 30 FY 2025 start bound');
assert.equal(j2025.fyEndDateISO, '2025-06-30', 'June 30 FY 2025 end bound');
assert.equal(j2025.totalPrincipal, 100000, 'June 30 FY 2025 includes only 30/06/2025 installment');
assert.equal(j2026.fyStartDateISO, '2025-07-01', 'June 30 FY 2026 start bound');
assert.equal(j2026.fyEndDateISO, '2026-06-30', 'June 30 FY 2026 end bound');
assert.equal(j2026.totalPrincipal, 600000, 'June 30 FY 2026 includes 01/07/2025 + 31/12/2025 + 30/06/2026');
assert.equal(j2027.totalPrincipal, 300000, 'June 30 FY 2027 includes 15/10/2026 installment');
assert.equal(boundaryJuneSched.selectedHorizonTotals?.outOfHorizonRowCount, 1, 'Out-of-horizon count tracks FY 2027 when horizon ends 2026');
assert.deepEqual(boundaryJuneSched.selectedHorizonTotals?.outOfHorizonYears, [2027], 'Out-of-horizon years tracks [2027]');

const boundaryDecSched = parserMod.rebuildScheduleSummaries(boundaryJuneSched.rows, boundaryJuneSched.metadata, 'December 31', [2024, 2025, 2026]);
assert.equal(boundaryDecSched.financialYearEnd, 'December 31', 'Rebuilt schedule records normalized December 31 FY end');
const d2025 = boundaryDecSched.annualSummaries.find(s => s.financialYear === 2025)!;
const d2026 = boundaryDecSched.annualSummaries.find(s => s.financialYear === 2026)!;
assert.equal(d2025.fyStartDateISO, '2025-01-01', 'Dec 31 FY 2025 start bound');
assert.equal(d2025.fyEndDateISO, '2025-12-31', 'Dec 31 FY 2025 end bound');
assert.equal(d2025.totalPrincipal, 450000, 'Dec 31 FY 2025 includes 30/06 + 01/07 + 31/12/2025');
assert.equal(d2026.totalPrincipal, 550000, 'Dec 31 FY 2026 includes 30/06 + 15/10/2026');
assert.equal(boundaryDecSched.selectedHorizonTotals?.outOfHorizonRowCount, 0, 'Dec 31 2024-2026 has zero out-of-horizon rows');

// C. Bidirectional Switching (Dec 31 -> June 30 -> Dec 31) with Active AI/Deterministic Loan Adjustment & Standard Schedule
const switchCsv = [
  'Original Loan Amount,2000000,Installment Frequency,Half-Yearly,No. of Installments,5',
  'Effective Date,01/10/2025,Rescheduled Principal,2000000,Annual Profit Rate,12.00%',
  'Event Type,EMI Date,Inst. Principal,Inst. Profit,Balance,Total',
  'Disbursement,01/10/2025,0,0,2000000,0',
  'Repayment 1,01/11/2025,100000,20000,1900000,120000',
  'Repayment 2,01/05/2026,300000,90000,1600000,390000',
  'Repayment 3,01/11/2026,400000,75000,1200000,475000',
  'Repayment 4,01/05/2027,500000,55000,700000,555000',
  'Repayment 5,01/11/2027,700000,35000,0,735000',
].join('\n');

const swBaseHistStore = Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(i => [i.year, { ...i }]));
const swBaseAssump: typeof engine.DEFAULT_PROJECTION_ASSUMPTIONS = {
  ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  selectedHistoricalYears: [2023, 2024, 2025],
  selectedProjectedYears: [2026, 2027, 2028],
  projectedYearsCount: 3,
  loanInterestRatePct: 12.0,
};

// Step 1: Implement under December 31 (effectiveDate 2025-10-01 is in FY 2025)
const swDecSched = parserMod.parseRepaymentScheduleText(switchCsv, 'December 31', [2023, 2024, 2025, 2026, 2027, 2028], 'SwitchTest.csv');
const swDecImpl = engine.implementRepaymentScheduleIntoModel({
  schedule: swDecSched,
  historicalYearsStore: swBaseHistStore,
  customProjectedOverrides: {},
  assumptions: swBaseAssump,
  financialYearEnd: 'December 31',
});
assert.equal(swDecImpl.historicalYearsStore[2025].repaymentOfBorrowings, 100000, 'Dec 31 FY 2025 captures Nov 2025 principal');
assert((swDecImpl.historicalYearsStore[2025].preEffectiveFinanceCost ?? 0) > 0, 'Dec 31 FY 2025 mid-year split captures pre-effective interest');
assert.equal(swDecImpl.customProjectedOverrides[2026].repaymentOfBorrowings, 700000, 'Dec 31 FY 2026 captures May+Nov 2026');
assert.equal(swDecImpl.customProjectedOverrides[2027].repaymentOfBorrowings, 1200000, 'Dec 31 FY 2027 settles remaining balance');
assert.equal(swDecImpl.customProjectedOverrides[2028].longTermBorrowings, 0, 'Dec 31 FY 2028 LT Loan is NIL');

// Step 2: Switch to June 30 (effectiveDate 2025-10-01 shifts to FY 2026!)
const swJuneSched = parserMod.rebuildScheduleSummaries(swDecSched.rows, swDecSched.metadata, 'June 30', [2023, 2024, 2025, 2026, 2027, 2028]);
const unlockClean = (rec: Record<number, any>) =>
  Object.fromEntries(
    Object.entries(rec).map(([k, v]) => [
      k,
      { ...v, isScheduleLocked: false, schedulePrincipalLocked: undefined, scheduleFinanceCostLocked: undefined, preEffectiveFinanceCost: undefined, capitalizedInterest: undefined },
    ])
  );
const swJuneImpl = engine.implementRepaymentScheduleIntoModel({
  schedule: swJuneSched,
  historicalYearsStore: unlockClean(swDecImpl.historicalYearsStore),
  customProjectedOverrides: unlockClean(swDecImpl.customProjectedOverrides),
  assumptions: swDecImpl.assumptions,
  financialYearEnd: 'June 30',
});
assert.equal(swJuneImpl.historicalYearsStore[2025].preEffectiveFinanceCost, undefined, 'Switching Dec 31 -> June 30 must clear stale preEffectiveFinanceCost on FY 2025');
assert.equal(swJuneImpl.historicalYearsStore[2025].isScheduleLocked, false, 'June 30 FY 2025 has no schedule rows so must not stay locked');
assert((swJuneImpl.customProjectedOverrides[2026].preEffectiveFinanceCost ?? 0) > 0, 'June 30 FY 2026 captures shifted pre-effective interest (01/07/2025-01/10/2025)');
assert.equal(swJuneImpl.customProjectedOverrides[2026].repaymentOfBorrowings, 400000, 'June 30 FY 2026 covers Jul 2025 - Jun 2026 (Nov 25 + May 26 = 400,000)');
assert.equal(swJuneImpl.customProjectedOverrides[2027].repaymentOfBorrowings, 900000, 'June 30 FY 2027 covers Jul 2026 - Jun 2027 (Nov 26 + May 27 = 900,000)');
assert.equal(swJuneImpl.customProjectedOverrides[2028].repaymentOfBorrowings, 700000, 'June 30 FY 2028 covers Jul 2027 - Jun 2028 (Nov 27 = 700,000)');
assert.equal(swJuneImpl.customProjectedOverrides[2028].longTermBorrowings, 0, 'June 30 FY 2028 LT Loan settles to NIL (0)');

// Verify AI / Deterministic loan adjustment + 5 Statements + CA Audit + Export under June 30
const swJuneInputs = [
  ...swJuneImpl.assumptions.selectedHistoricalYears!.map(y => swJuneImpl.historicalYearsStore[y]),
  ...swJuneImpl.assumptions.selectedProjectedYears!.map(y => swJuneImpl.customProjectedOverrides[y]),
];
const swJunePayload = engine.buildAILoanAdjustmentRequestPayload({
  schedule: swJuneSched,
  allYearsInputs: swJuneInputs,
  financialYearEnd: 'June 30',
  assumptions: swJuneImpl.assumptions,
});
assert.equal(swJunePayload.financialYearEnd, 'June 30', 'June payload FY end must be June 30');
assert.equal(swJunePayload.modelYears.find(m => m.year === 2024)!.fyTotalDays, 366, 'June 30 FY 2024 includes Feb 29, 2024 -> 366 days');
assert.equal(swJunePayload.modelYears.find(m => m.year === 2025)!.fyTotalDays, 365, 'June 30 FY 2025 has 365 days');
const swJuneDetPlan = detLoanMod.computeDeterministicLoanAdjustmentYears({
  financialYearEnd: swJunePayload.financialYearEnd,
  applicableInterestRatePct: swJunePayload.applicableInterestRatePct,
  investmentAmount: swJunePayload.schedule.rescheduledPrincipal ?? swJunePayload.schedule.grandTotalPrincipal,
  openingOutstandingPrincipal: swJunePayload.schedule.openingOutstandingPrincipal ?? swJunePayload.schedule.grandTotalPrincipal,
  originalLoanAmount: swJunePayload.schedule.originalLoanAmount ?? 0,
  disbursementDateRaw: swJunePayload.schedule.disbursementDate ?? swJunePayload.schedule.effectiveDateISO,
  effectiveDateISO: swJunePayload.schedule.effectiveDateISO,
  grandTotalPrincipal: swJunePayload.schedule.grandTotalPrincipal,
  grandTotalProfit: swJunePayload.schedule.grandTotalProfit,
  annualSummaries: swJunePayload.schedule.annualSummaries,
  modelYears: swJunePayload.modelYears,
});
const swJuneAiApplied = engine.applyAIBasedLoanAdjustmentToModel({
  aiPlan: {
    generatedAt: new Date().toISOString(),
    modelUsed: 'deterministic-verifier',
    methodologySummary: swJuneDetPlan.methodologySummary,
    disbursementDateISO: swJuneDetPlan.disbursementDateISO,
    reportingYearEnd: swJuneDetPlan.reportingYearEnd,
    investmentAmount: swJuneDetPlan.investmentAmount,
    applicableInterestRatePct: swJuneDetPlan.applicableInterestRatePct,
    isFinalProjectedYearNil: swJuneDetPlan.isFinalProjectedYearNil,
    years: swJuneDetPlan.years,
  },
  schedule: swJuneSched,
  historicalYearsStore: unlockClean(swJuneImpl.historicalYearsStore),
  customProjectedOverrides: unlockClean(swJuneImpl.customProjectedOverrides),
  assumptions: swJuneImpl.assumptions,
  financialYearEnd: 'June 30',
});
const swJuneOrdered = [
  ...swJuneAiApplied.assumptions.selectedHistoricalYears!.map(y => swJuneAiApplied.historicalYearsStore[y]),
  ...swJuneAiApplied.assumptions.selectedProjectedYears!.map(y => swJuneAiApplied.customProjectedOverrides[y]),
];
const swJuneFa = engine.calculateScheduleOfFixedAssets(swJuneOrdered);
const swJuneInc = engine.calculateIncomeStatement(swJuneOrdered, swJuneFa);
const swJuneCf = engine.calculateCashFlowStatement(swJuneOrdered, swJuneInc, swJuneFa);
const swJuneEq = engine.calculateEquityStatement(swJuneOrdered, swJuneInc);
const swJuneBs = engine.calculateBalanceSheet(swJuneOrdered, swJuneEq, swJuneFa, swJuneCf, undefined, swJuneInc);
assert(swJuneBs.every(b => Math.abs(b.balanceCheck) < 0.01), 'June 30 AI/det BS must balance 0.00');
assert(swJuneCf.every(c => c.reconciliationStatus === 'RECONCILED'), 'June 30 AI/det CF must reconcile');
assert.equal(swJuneBs[swJuneBs.length - 1].longTermBorrowings, 0, 'June 30 final LT loan must equal 0');

const swJuneProfile = { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'June 30' as const };
const swJuneLoanRep = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: swJuneOrdered,
  companyProfile: swJuneProfile,
  assumptions: swJuneAiApplied.assumptions,
  parsedSchedule: swJuneSched,
  isScheduleImplemented: true,
});
assert.equal(swJuneLoanRep.financialYearEnd, 'June 30', 'Loan report must report June 30');
assert.equal(swJuneLoanRep.failCount, 0, 'June 30 16-item loan report must have 0 fails');
assert.equal(swJuneLoanRep.checklist.find(c => c.code === 'CHK-08')!.severity, 'pass', 'CHK-08 must pass under June 30');

const swJuneAudit = auditMod.runComprehensiveCharteredAudit({
  inputs: swJuneOrdered,
  incomeStatements: swJuneInc,
  balanceSheets: swJuneBs,
  cashFlowStatements: swJuneCf,
  equityStatements: swJuneEq,
  fixedAssetsSchedule: swJuneFa,
  debtServiceCoverage: engine.calculateDebtServiceCoverage(swJuneOrdered, swJuneInc, swJuneBs, swJuneCf, swJuneSched),
  assumptions: swJuneAiApplied.assumptions,
  companyProfile: swJuneProfile,
  cellOverrides: {},
  statementConfig: engine.DEFAULT_STATEMENT_CONFIG_ITEMS,
  parsedSchedule: swJuneSched,
  isScheduleImplemented: true,
  loanIntegrationReport: swJuneLoanRep,
});
assert(
  swJuneAudit.passedChecks.some(c => c.id === 'pass-fy-period-boundaries' && c.label.includes('June 30')),
  'CA Audit must explicitly verify June 30 period boundaries'
);

// Step 3: Switch back June 30 -> December 31 and confirm full symmetry
const swBackDecSched = parserMod.rebuildScheduleSummaries(swJuneSched.rows, swJuneSched.metadata, 'December 31', swJuneOrdered.map(y => y.year));
const swBackDecImpl = engine.implementRepaymentScheduleIntoModel({
  schedule: swBackDecSched,
  historicalYearsStore: unlockClean(swJuneAiApplied.historicalYearsStore),
  customProjectedOverrides: unlockClean(swJuneAiApplied.customProjectedOverrides),
  assumptions: swJuneAiApplied.assumptions,
  financialYearEnd: 'December 31',
});
assert.equal(swBackDecImpl.historicalYearsStore[2025].repaymentOfBorrowings, 100000, 'Switching June 30 -> Dec 31 restores FY 2025 Nov 2025 repayment');
assert.equal(swBackDecImpl.customProjectedOverrides[2026].repaymentOfBorrowings, 700000, 'Switching June 30 -> Dec 31 restores FY 2026 700,000 repayment');
assert.equal(swBackDecImpl.customProjectedOverrides[2027].repaymentOfBorrowings, 1200000, 'Switching June 30 -> Dec 31 restores FY 2027 1,200,000 repayment');
assert.equal(swBackDecImpl.customProjectedOverrides[2028].longTermBorrowings, 0, 'Switching June 30 -> Dec 31 maintains NIL terminal LT loan');

// Verify Excel/Word/PDF exports under June 30 show 30.06.YYYY and 01.07..30.06 period labels
capturedWorkbooks.length = 0;
exportsMod.clearCapturedDocxExportsForTest();
const swJunePrevFmt = engine.buildPreviousFormatData(swJuneOrdered, swJuneInc, swJuneBs, swJuneCf, swJuneEq, swJuneFa, undefined, 'June 30');
const swJuneProjFmt = engine.buildProjectedFormatData(swJuneOrdered, swJuneInc, swJuneBs, swJuneCf, swJuneEq, swJuneFa, undefined, 'June 30');
const swJuneNotes = engine.generateNotesToFinancialStatements(swJuneProfile, swJuneOrdered.map(y => y.year), swJuneInc, swJuneBs, swJuneCf, swJuneFa);
const swJuneDscr = engine.calculateDebtServiceCoverage(swJuneOrdered, swJuneInc, swJuneBs, swJuneCf, swJuneSched);

exportsMod.exportPreviousFinancialsExcel(swJuneProfile, swJunePrevFmt, swJuneNotes, 's22_june_prev.xlsx');
exportsMod.exportProjectedFinancialsExcel(swJuneProfile, swJuneProjFmt, 's22_june_proj.xlsx');
exportsMod.exportRepaymentScheduleExcel(swJuneProfile, swJuneSched, swJuneDscr, 's22_june_sched.xlsx', swJuneLoanRep);
assert.equal(capturedWorkbooks.length, 3, 'Expected 3 June 30 workbooks');
for (const { wb } of capturedWorkbooks) {
  validateFormulaCells(wb);
}
const s22PrevCsv = xlsxCjs.utils.sheet_to_csv(capturedWorkbooks[0].wb.Sheets[capturedWorkbooks[0].wb.SheetNames[0]]);
assert(s22PrevCsv.includes('30 JUNE') || s22PrevCsv.includes('30.06.'), 'June 30 previous Excel export must carry 30 JUNE / 30.06 headers');
const s22AnnualCsv = xlsxCjs.utils.sheet_to_csv(capturedWorkbooks[2].wb.Sheets['2. Annual Debt Summary']);
assert(s22AnnualCsv.includes('01.07.2025') && s22AnnualCsv.includes('30.06.2026'), 'June 30 schedule summary export must carry 01.07.2025–30.06.2026 bounds');
await exportsMod.exportRepaymentScheduleWord(swJuneProfile, swJuneSched, swJuneDscr, 's22_june_sched.docx', swJuneLoanRep);
assert.equal(exportsMod.getCapturedDocxExportsForTest().length, 1, 'Expected June 30 schedule Word export');
exportsMod.exportRepaymentSchedulePdf(swJuneProfile, swJuneSched, swJuneDscr, 's22_june_sched.pdf', swJuneLoanRep);
assert(nodeFs.existsSync('s22_june_sched.pdf'), 'Expected June 30 schedule PDF export');
try { nodeFs.unlinkSync('s22_june_sched.pdf'); } catch {}

// ---------------- SECTION 23: AI-BASED FINANCIAL PERIOD-WISE INTEGRATION OF REPAYMENT SCHEDULE ---------------- //
console.log('Running Section 23: AI-Based Financial Period-Wise Integration of Repayment Schedule...');
const periodAnalyzerMod = await import('./src/services/aiSchedulePeriodAnalyzer');

const s23BoundaryCsv = [
  'Rescheduled Principal,1200000,Effective Date,01/01/2026,Interval,Quarterly,Annual Profit Rate,12%',
  'Event Type,EMI Date,Inst. Principal,Inst. Profit,Balance,Total',
  'Disbursement,01/01/2026,0,0,1200000,0',
  'Repayment 1,30/06/2026,200000,72000,1000000,272000',
  'Repayment 2,01/07/2026,250000,60000,750000,310000',
  'Repayment 3,31/12/2026,350000,45000,400000,395000',
  'Repayment 4,01/01/2027,400000,24000,0,424000',
].join('\n');

// A. Exact payment-date period bucketing under June 30 vs December 31
const s23JuneSched = parserMod.parseRepaymentScheduleText(
  s23BoundaryCsv,
  'June 30',
  [2023, 2024, 2025, 2026, 2027],
  'S23_PeriodBoundary.csv'
);
const s23DetJune = periodAnalyzerMod.computeDeterministicPeriodWiseAllocations({
  rows: s23JuneSched.rows,
  financialYearEnd: 'June 30',
  includePreEffectiveRows: false,
});
assert.equal(s23DetJune.periodAllocations.length, 2, 'June 30 allocates 30/06/2026 to FY2026 and 01/07+31/12/2026+01/01/2027 to FY2027');
assert.deepEqual(
  s23DetJune.periodAllocations[0],
  {
    financialYear: 2026,
    fyStartDateISO: '2025-07-01',
    fyEndDateISO: '2026-06-30',
    periodLabel: '01.07.2025 – 30.06.2026',
    installmentCount: 1,
    firstPaymentDateISO: '2026-06-30',
    lastPaymentDateISO: '2026-06-30',
    cumulativeInstPrincipal: 200000,
    cumulativeInstProfit: 72000,
    closingBalance: 1000000,
  },
  'June 30 FY2026 includes strictly 30/06/2026 payment'
);
assert.equal(s23DetJune.periodAllocations[1].financialYear, 2027, 'June 30 next period is FY2027');
assert.equal(s23DetJune.periodAllocations[1].cumulativeInstPrincipal, 1000000, 'June 30 FY2027 cumulative Inst. Principal = 250k + 350k + 400k');
assert.equal(s23DetJune.periodAllocations[1].cumulativeInstProfit, 129000, 'June 30 FY2027 cumulative Inst. Profit = 60k + 45k + 24k');
assert.equal(s23DetJune.periodAllocations[1].firstPaymentDateISO, '2026-07-01', 'June 30 FY2027 starts 2026-07-01');
assert.equal(s23DetJune.periodAllocations[1].lastPaymentDateISO, '2027-01-01', 'June 30 FY2027 ends 2027-01-01');

// B. AI Reconciliation Acceptance, Rounding Drift Harmonization & Strict Rejection
const s23AcceptedAI = periodAnalyzerMod.reconcileAndValidatePeriodWiseAIPlan({
  aiPayload: {
    methodologySummary: 'Allocated installments by payment date into June 30 FY boundaries.',
    periodAllocations: [
      { financialYear: 2026, installmentCount: 1, cumulativeInstPrincipal: 200000, cumulativeInstProfit: 72000, reasoning: '2026-06-30 inside FY2026' },
      { financialYear: 2027, installmentCount: 3, cumulativeInstPrincipal: 1000000, cumulativeInstProfit: 129000, reasoning: '01/07/26..01/01/27 inside FY2027' },
    ],
  },
  deterministic: s23DetJune,
});
assert.equal(s23AcceptedAI.valid, true, 'Exact AI period allocation must validate cleanly');
assert.equal(s23AcceptedAI.warnings.length, 0, 'Exact match produces zero warnings');

const s23DriftAI = periodAnalyzerMod.reconcileAndValidatePeriodWiseAIPlan({
  aiPayload: {
    methodologySummary: 'Minor rounding drift check.',
    periodAllocations: [
      { financialYear: 2026, installmentCount: 1, cumulativeInstPrincipal: 200050, cumulativeInstProfit: 72000, reasoning: 'drifted' },
      { financialYear: 2027, installmentCount: 3, cumulativeInstPrincipal: 1000000, cumulativeInstProfit: 129000, reasoning: 'exact' },
    ],
  },
  deterministic: s23DetJune,
});
assert.equal(s23DriftAI.valid, true, 'Drift reconciles cleanly back to exact sum');
assert.equal(s23DriftAI.periodAllocations[0].cumulativeInstPrincipal, 200000, 'Harmonizes drifted AI principal to exact schedule sum');
assert(s23DriftAI.warnings.length > 0, 'Emits harmonization warning when AI drifts');

const s23RejectedMissing = periodAnalyzerMod.reconcileAndValidatePeriodWiseAIPlan({
  aiPayload: {
    methodologySummary: 'Missing FY 2027.',
    periodAllocations: [
      { financialYear: 2026, installmentCount: 1, cumulativeInstPrincipal: 200000, cumulativeInstProfit: 72000, reasoning: 'only 2026' },
    ],
  },
  deterministic: s23DetJune,
});
assert.equal(s23RejectedMissing.valid, false, 'Must reject AI payload missing any required FY');

const s23RejectedNeg = periodAnalyzerMod.reconcileAndValidatePeriodWiseAIPlan({
  aiPayload: {
    methodologySummary: 'Corrupt negative amount.',
    periodAllocations: [
      { financialYear: 2026, installmentCount: 1, cumulativeInstPrincipal: -100, cumulativeInstProfit: 72000, reasoning: 'bad' },
      { financialYear: 2027, installmentCount: 3, cumulativeInstPrincipal: 1000000, cumulativeInstProfit: 129000, reasoning: 'ok' },
    ],
  },
  deterministic: s23DetJune,
});
assert.equal(s23RejectedNeg.valid, false, 'Must reject negative cumulative totals from AI');

// C. Attach AI Period Analysis to ParsedRepaymentSchedule & Verify Model/Statement Population
const s23JuneAnalysisObj = {
  analyzedAt: new Date().toISOString(),
  modelUsed: 'gemini-4-hydrogen',
  financialYearEnd: 'June 30' as const,
  rowsSignature: s23DetJune.rowsSignature,
  methodologySummary: s23AcceptedAI.methodologySummary,
  boundaryVerified: true,
  preEffectiveExcludedCount: 0,
  grandTotalPrincipal: s23DetJune.grandTotalPrincipal,
  grandTotalProfit: s23DetJune.grandTotalProfit,
  periodAllocations: s23AcceptedAI.periodAllocations,
};
const s23JuneEnriched = parserMod.applyAIPeriodAnalysisToSchedule(s23JuneSched, s23JuneAnalysisObj);
assert(s23JuneEnriched.aiPeriodAnalysis?.boundaryVerified, 'AI period analysis attached cleanly onto June 30 schedule');

// Preserve valid AI analysis across model horizon change, drop when FY end switches to Dec 31
const s23HorizonExpanded = parserMod.rebuildScheduleSummaries(
  s23JuneEnriched.rows,
  s23JuneEnriched.metadata,
  'June 30',
  [2023, 2024, 2025, 2026, 2027, 2028],
  undefined,
  { existingAiPeriodAnalysis: s23JuneEnriched.aiPeriodAnalysis }
);
assert(s23HorizonExpanded.aiPeriodAnalysis, 'Matching AI period analysis is preserved when model horizon updates');

const s23DecSwitched = parserMod.rebuildScheduleSummaries(
  s23JuneEnriched.rows,
  s23JuneEnriched.metadata,
  'December 31',
  [2023, 2024, 2025, 2026, 2027],
  undefined,
  { existingAiPeriodAnalysis: s23JuneEnriched.aiPeriodAnalysis }
);
assert.equal(s23DecSwitched.aiPeriodAnalysis, undefined, 'Stale June 30 AI period analysis is stripped when switching to December 31');

// Switch to Dec 31 and verify re-computed AI Period Analysis allocates 30/06 + 01/07 + 31/12/2026 into FY 2026
const s23DetDec = periodAnalyzerMod.computeDeterministicPeriodWiseAllocations({
  rows: s23DecSwitched.rows,
  financialYearEnd: 'December 31',
  includePreEffectiveRows: false,
});
assert.equal(s23DetDec.periodAllocations[0].financialYear, 2026, 'Dec 31 starts FY2026');
assert.equal(s23DetDec.periodAllocations[0].cumulativeInstPrincipal, 800000, 'Dec 31 FY2026 Inst. Principal = 200k + 250k + 350k');
assert.equal(s23DetDec.periodAllocations[0].cumulativeInstProfit, 177000, 'Dec 31 FY2026 Inst. Profit = 72k + 60k + 45k');
assert.equal(s23DetDec.periodAllocations[1].financialYear, 2027, 'Dec 31 FY2027 gets 01/01/2027');
assert.equal(s23DetDec.periodAllocations[1].cumulativeInstPrincipal, 400000, 'Dec 31 FY2027 Inst. Principal = 400k');
assert.equal(s23DetDec.periodAllocations[1].cumulativeInstProfit, 24000, 'Dec 31 FY2027 Inst. Profit = 24k');

const s23DecEnriched = parserMod.applyAIPeriodAnalysisToSchedule(s23DecSwitched, {
  analyzedAt: new Date().toISOString(),
  modelUsed: 'gemini-4-hydrogen',
  financialYearEnd: 'December 31',
  rowsSignature: s23DetDec.rowsSignature,
  methodologySummary: 'Allocated installments into calendar year boundaries.',
  boundaryVerified: true,
  preEffectiveExcludedCount: 0,
  grandTotalPrincipal: s23DetDec.grandTotalPrincipal,
  grandTotalProfit: s23DetDec.grandTotalProfit,
  periodAllocations: s23DetDec.periodAllocations,
});
// Stale June analysis rejected on Dec schedule
assert.equal(
  parserMod.applyAIPeriodAnalysisToSchedule(s23DecSwitched, s23JuneAnalysisObj).aiPeriodAnalysis,
  undefined,
  'Mismatched FY-end AI analysis must never attach to Dec 31 schedule'
);

// End-to-end model & statement propagation under both June 30 and December 31
const s23HistStore = Object.fromEntries(engine.INITIAL_HISTORICAL_INPUTS.map(i => [i.year, { ...i }]));
const s23Assump: typeof engine.DEFAULT_PROJECTION_ASSUMPTIONS = {
  ...engine.DEFAULT_PROJECTION_ASSUMPTIONS,
  selectedHistoricalYears: [2023, 2024, 2025],
  selectedProjectedYears: [2026, 2027],
  projectedYearsCount: 2,
  loanInterestRatePct: 12.0,
};

const s23JuneModel = engine.implementRepaymentScheduleIntoModel({
  schedule: s23JuneEnriched,
  historicalYearsStore: s23HistStore,
  customProjectedOverrides: {},
  assumptions: s23Assump,
  financialYearEnd: 'June 30',
});
assert(
  (s23JuneModel.customProjectedOverrides[2026].preEffectiveFinanceCost ?? 0) > 0,
  'June 30 mid-year 01/01/2026 effective date accrues pre-effective interest for 01/07/2025..01/01/2026'
);
assert.equal(
  Math.round(
    ((s23JuneModel.customProjectedOverrides[2026].financeCost ?? 0) -
      (s23JuneModel.customProjectedOverrides[2026].preEffectiveFinanceCost ?? 0)) *
      100
  ) / 100,
  72000,
  'June 30 FY2026 post-effective Financial Expenses portion = cumulative Inst. Profit (72,000)'
);
assert.equal(s23JuneModel.customProjectedOverrides[2026].repaymentOfBorrowings, 200000, 'June 30 FY2026 Repayment of Borrowings = cumulative Inst. Principal (200,000)');
assert.equal(s23JuneModel.customProjectedOverrides[2027].financeCost, 129000, 'June 30 FY2027 Financial Expenses = cumulative Inst. Profit (129,000)');
assert.equal(s23JuneModel.customProjectedOverrides[2027].repaymentOfBorrowings, 1000000, 'June 30 FY2027 Repayment of Borrowings = cumulative Inst. Principal (1,000,000)');

const s23JuneInputs = [
  ...s23JuneModel.assumptions.selectedHistoricalYears!.map(y => s23JuneModel.historicalYearsStore[y]),
  ...s23JuneModel.assumptions.selectedProjectedYears!.map(y => s23JuneModel.customProjectedOverrides[y]),
];
const s23JFa = engine.calculateScheduleOfFixedAssets(s23JuneInputs);
const s23JInc = engine.calculateIncomeStatement(s23JuneInputs, s23JFa);
const s23JCf = engine.calculateCashFlowStatement(s23JuneInputs, s23JInc, s23JFa);
const s23JEq = engine.calculateEquityStatement(s23JuneInputs, s23JInc);
const s23JBs = engine.calculateBalanceSheet(s23JuneInputs, s23JEq, s23JFa, s23JCf, undefined, s23JInc);
const s23JPrevFmt = engine.buildPreviousFormatData(s23JuneInputs, s23JInc, s23JBs, s23JCf, s23JEq, s23JFa, undefined, 'June 30');
const s23JProjFmt = engine.buildProjectedFormatData(s23JuneInputs, s23JInc, s23JBs, s23JCf, s23JEq, s23JFa, undefined, 'June 30');
assert.equal(
  s23JInc.find(y => y.year === 2026)!.financeCost,
  s23JuneModel.customProjectedOverrides[2026].financeCost,
  'Income Statement FY2026 Finance Cost synced to June 30 schedule allocation'
);
assert.equal(
  s23JCf.find(y => y.year === 2026)!.repaymentOfBorrowings,
  200000,
  'Cash Flow FY2026 Repayment of Borrowings synced to June 30 Inst. Principal (200,000)'
);
assert.equal(
  s23JProjFmt.find(y => y.year === 2026)!.financialExpenses,
  s23JuneModel.customProjectedOverrides[2026].financeCost,
  'Projected format FY2026 Financial Expenses synced to AI period profit'
);
assert.equal(s23JProjFmt.find(y => y.year === 2026)!.cfRedeemLongTermDebt, -200000, 'Projected format FY2026 Redeem Long-Term Debt synced to AI period principal (-200,000)');
assert.equal(s23JProjFmt.find(y => y.year === 2026)!.note7LoanRepaid, 200000, 'Projected format FY2026 Note 7 Loan Repaid synced to AI period principal');
assert.equal(s23JProjFmt.find(y => y.year === 2027)!.financialExpenses, 129000, 'Projected format FY2027 Financial Expenses synced to AI period profit');
assert.equal(s23JProjFmt.find(y => y.year === 2027)!.cfRedeemLongTermDebt, -1000000, 'Projected format FY2027 Redeem Long-Term Debt synced to AI period principal (-1,000,000)');
assert.equal(s23JProjFmt.find(y => y.year === 2027)!.note7LoanRepaid, 1000000, 'Projected format FY2027 Note 7 Loan Repaid synced to AI period principal');
assert.equal(s23JPrevFmt.length, 3, 'Previous format covers 3 historical years [2023, 2024, 2025]');

// Boundary-start June 30 effective date (01/07/2025 -> zero mid-year pre-effective split, exact 72,000)
const s23ExactJuneBoundarySched = parserMod.parseRepaymentScheduleText(
  s23BoundaryCsv.replace('Effective Date,01/01/2026', 'Effective Date,01/07/2025').replace('Disbursement,01/01/2026', 'Disbursement,01/07/2025'),
  'June 30',
  [2023, 2024, 2025, 2026, 2027],
  'S23_ExactJuneStart.csv'
);
const s23ExactJuneModel = engine.implementRepaymentScheduleIntoModel({
  schedule: s23ExactJuneBoundarySched,
  historicalYearsStore: s23HistStore,
  customProjectedOverrides: {},
  assumptions: s23Assump,
  financialYearEnd: 'June 30',
});
assert.equal(s23ExactJuneModel.customProjectedOverrides[2026].financeCost, 72000, 'Exact June 30 start FY2026 Financial Expenses = exact Inst. Profit (72,000)');

// Verify Excel, Word, and PDF exports include AI Period-Wise Mapping annotations without breaking formulas
capturedWorkbooks.length = 0;
exportsMod.clearCapturedDocxExportsForTest();
const s23JProfile = { ...engine.INITIAL_COMPANY_PROFILE, financialYearEnd: 'June 30' as const };
const s23JDscr = engine.calculateDebtServiceCoverage(s23JuneInputs, s23JInc, s23JBs, s23JCf, s23JuneEnriched);
const s23JReport = engine.computeComprehensiveLoanIntegration({
  allYearsInputs: s23JuneInputs,
  companyProfile: s23JProfile,
  assumptions: s23JuneModel.assumptions,
  parsedSchedule: s23JuneEnriched,
  isScheduleImplemented: true,
});
exportsMod.exportRepaymentScheduleExcel(s23JProfile, s23JuneEnriched, s23JDscr, 's23_ai_period.xlsx', s23JReport);
assert.equal(capturedWorkbooks.length, 1, 'Expected S23 Excel workbook');
validateFormulaCells(capturedWorkbooks[0].wb);
const s23AnnualCsv = xlsxCjs.utils.sheet_to_csv(capturedWorkbooks[0].wb.Sheets['2. Annual Debt Summary']);
assert(s23AnnualCsv.includes('AI Period-Wise Mapping') && s23AnnualCsv.includes('gemini-4-hydrogen'), 'Annual Debt Summary sheet carries AI Period-Wise Mapping annotation');
const s23AuditCsv = xlsxCjs.utils.sheet_to_csv(capturedWorkbooks[0].wb.Sheets['Loan Audit & Roll-Forward']);
assert(s23AuditCsv.includes('AI Period-Wise Mapping Status'), 'Loan Audit sheet carries AI Period-Wise Mapping Status');
await exportsMod.exportRepaymentScheduleWord(s23JProfile, s23JuneEnriched, s23JDscr, 's23_ai_period.docx', s23JReport);
assert.equal(exportsMod.getCapturedDocxExportsForTest().length, 1, 'Expected S23 Word export');
exportsMod.exportRepaymentSchedulePdf(s23JProfile, s23JuneEnriched, s23JDscr, 's23_ai_period.pdf', s23JReport);
assert(nodeFs.existsSync('s23_ai_period.pdf'), 'Expected S23 PDF export');
try { nodeFs.unlinkSync('s23_ai_period.pdf'); } catch {}

// Switch same schedule to December 31 and verify Financial Expenses & Repayment of Borrowings update symmetrically
const s23DecModel = engine.implementRepaymentScheduleIntoModel({
  schedule: s23DecEnriched,
  historicalYearsStore: s23HistStore,
  customProjectedOverrides: {},
  assumptions: s23Assump,
  financialYearEnd: 'December 31',
});
assert.equal(s23DecModel.customProjectedOverrides[2026].financeCost, 177000, 'Dec 31 FY2026 Financial Expenses = 177,000');
assert.equal(s23DecModel.customProjectedOverrides[2026].repaymentOfBorrowings, 800000, 'Dec 31 FY2026 Repayment of Borrowings = 800,000');
assert.equal(s23DecModel.customProjectedOverrides[2027].financeCost, 24000, 'Dec 31 FY2027 Financial Expenses = 24,000');
assert.equal(s23DecModel.customProjectedOverrides[2027].repaymentOfBorrowings, 400000, 'Dec 31 FY2027 Repayment of Borrowings = 400,000');

console.log('ALL VERIFICATION CHECKS PASSED! Workbooks:', capturedWorkbooks.map(c => c.filename), 'Docx:', s12Docx.map(d => `${d.filename}(${d.size}B)`));









