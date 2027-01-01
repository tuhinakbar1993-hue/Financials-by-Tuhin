/**
 * Cloudflare Worker entry point for Financials with Tuhin.
 * Preserves 100% of the server-side Gemini API endpoints, models, prompts, schemas,
 * validation rules, caching, retry/fallback chains, and SSE streaming from server.ts,
 * while serving all static frontend assets and SPA routes via the ASSETS binding.
 *
 * Local Node.js / AI Studio development continues to use server.ts unchanged.
 */

import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import {
  computeDeterministicLoanAdjustmentYears,
  reconcileAndValidateAIPlanYears,
} from '../src/services/deterministicLoanAdjustment';
import {
  CompactScheduleRowInput,
  computeDeterministicPeriodWiseAllocations,
  normalizePeriodFyEnd,
  reconcileAndValidatePeriodWiseAIPlan,
} from '../src/services/aiSchedulePeriodAnalyzer';

interface Fetcher {
  fetch(input: RequestInfo | URL, init?: RequestInit): Promise<Response>;
}

interface ExecutionContext {
  waitUntil(promise: Promise<unknown>): void;
  passThroughOnException(): void;
}

export interface Env {
  ASSETS: Fetcher;
  GEMINI_API_KEY?: string;
}

const PRIMARY_GEMINI_MODEL = 'gemini-4-hydrogen';
const BACKUP_GEMINI_MODEL = 'gemini-3.1-flash-lite';
const AI_FALLBACK_CHAIN: readonly string[] = [PRIMARY_GEMINI_MODEL, BACKUP_GEMINI_MODEL];
const RECONCILIATION_FALLBACK_CHAIN: readonly string[] = [PRIMARY_GEMINI_MODEL, 'gemini-3.5-flash-lite'];

const CACHE_TTL_MS = 30 * 60 * 1000;
const MAX_CACHE_ENTRIES = 64;
const MAX_JSON_BODY_BYTES = 25 * 1024 * 1024; // 25 MB limit matching server.ts

const LOAN_ATTEMPT_TIMEOUT_MS = 18_000;
const OCR_ATTEMPT_TIMEOUT_MS = 28_000;
const EXCEL_PARSE_ATTEMPT_TIMEOUT_MS = 55_000;
const EXCEL_REPORT_GEN_TIMEOUT_MS = 30_000;
const RECONCILIATION_ATTEMPT_TIMEOUT_MS = 35_000;

const geminiClientPool = new Map<string, GoogleGenAI>();
function getGeminiClient(apiKey: string): GoogleGenAI {
  let client = geminiClientPool.get(apiKey);
  if (!client) {
    client = new GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          'User-Agent': 'aistudio-build',
        },
      },
    });
    if (geminiClientPool.size >= 8) {
      const oldestKey = geminiClientPool.keys().next().value;
      if (oldestKey) geminiClientPool.delete(oldestKey);
    }
    geminiClientPool.set(apiKey, client);
  }
  return client;
}

interface CacheEntry<T> {
  expiresAt: number;
  value: T;
}

function getCachedEntry<T>(cache: Map<string, CacheEntry<T>>, key: string): T | null {
  const hit = cache.get(key);
  if (!hit) return null;
  if (Date.now() > hit.expiresAt) {
    cache.delete(key);
    return null;
  }
  cache.delete(key);
  cache.set(key, hit);
  return hit.value;
}

function setCachedEntry<T>(cache: Map<string, CacheEntry<T>>, key: string, value: T): void {
  if (cache.has(key)) cache.delete(key);
  while (cache.size >= MAX_CACHE_ENTRIES) {
    const oldestKey = cache.keys().next().value;
    if (!oldestKey) break;
    cache.delete(oldestKey);
  }
  cache.set(key, { expiresAt: Date.now() + CACHE_TTL_MS, value });
}

async function hashPayload(input: string): Promise<string> {
  const encoded = new TextEncoder().encode(input);
  const digest = await crypto.subtle.digest('SHA-256', encoded);
  const bytes = new Uint8Array(digest);
  let hex = '';
  for (let i = 0; i < bytes.length; i++) {
    hex += bytes[i].toString(16).padStart(2, '0');
  }
  return hex;
}

function sleep(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function calcJitteredBackoffMs(attemptIndex: number, baseMs = 650): number {
  const exp = Math.min(4500, baseMs * Math.pow(2, attemptIndex));
  const jitter = Math.floor(Math.random() * Math.max(250, Math.round(exp * 0.45)));
  return exp + jitter;
}

function withTimeout<T>(promise: Promise<T>, timeoutMs: number, label: string): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => {
      reject(new Error(`AI request timed out after ${Math.round(timeoutMs / 1000)}s (${label}).`));
    }, timeoutMs);
    promise.then(
      val => {
        clearTimeout(timer);
        resolve(val);
      },
      err => {
        clearTimeout(timer);
        reject(err);
      }
    );
  });
}

function jsonResponse(data: unknown, status = 200): Response {
  return new Response(JSON.stringify(data), {
    status,
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store',
    },
  });
}

async function readJsonBody(request: Request): Promise<{ ok: true; data: unknown } | { ok: false; response: Response }> {
  const contentLengthHeader = request.headers.get('content-length');
  if (contentLengthHeader) {
    const contentLength = Number(contentLengthHeader);
    if (Number.isFinite(contentLength) && contentLength > MAX_JSON_BODY_BYTES) {
      return {
        ok: false,
        response: jsonResponse({ error: 'Request payload exceeds the 25 MB limit.', retryable: false }, 413),
      };
    }
  }

  let rawText: string;
  try {
    rawText = await request.text();
  } catch {
    return {
      ok: false,
      response: jsonResponse({ error: 'Unable to read request body.', retryable: false }, 400),
    };
  }

  if (rawText.length > MAX_JSON_BODY_BYTES) {
    return {
      ok: false,
      response: jsonResponse({ error: 'Request payload exceeds the 25 MB limit.', retryable: false }, 413),
    };
  }

  if (!rawText.trim()) {
    return { ok: true, data: {} };
  }

  try {
    return { ok: true, data: JSON.parse(rawText) };
  } catch {
    return {
      ok: false,
      response: jsonResponse({ error: 'Invalid JSON request body.', retryable: false }, 400),
    };
  }
}

interface ClassifiedAIError {
  status: number;
  retryable: boolean;
  isModelNotFound: boolean;
  shortReason: string;
  userMessage: string;
}

function classifyGeminiError(err: unknown): ClassifiedAIError {
  const rawMsg = err instanceof Error ? err.message : String(err || 'Unknown AI service error');
  const lower = rawMsg.toLowerCase();

  if (
    lower.includes('api key') ||
    lower.includes('api_key_invalid') ||
    lower.includes('permission_denied') ||
    lower.includes('permission') ||
    lower.includes('403') ||
    lower.includes('401') ||
    lower.includes('unauthenticated')
  ) {
    return {
      status: 403,
      retryable: false,
      isModelNotFound: false,
      shortReason: 'Authentication Failed (403)',
      userMessage: `Gemini API authentication failed (${rawMsg}). Check GEMINI_API_KEY in Cloudflare Workers & Pages > Settings > Variables and Secrets.`,
    };
  }

  if (lower.includes('not_found') || lower.includes('404') || lower.includes('model is not found')) {
    return {
      status: 404,
      retryable: true,
      isModelNotFound: true,
      shortReason: 'Model Unavailable (404)',
      userMessage: `Selected AI model is currently unavailable (${rawMsg}).`,
    };
  }

  if (
    lower.includes('429') ||
    lower.includes('resource_exhausted') ||
    lower.includes('quota') ||
    lower.includes('rate limit')
  ) {
    return {
      status: 429,
      retryable: true,
      isModelNotFound: false,
      shortReason: 'Rate Limit (429)',
      userMessage: 'AI service rate limit temporarily reached. Please wait a few seconds and retry—your uploaded schedule and data remain preserved.',
    };
  }

  if (lower.includes('timed out') || lower.includes('timeout') || lower.includes('deadline_exceeded') || lower.includes('504')) {
    return {
      status: 504,
      retryable: true,
      isModelNotFound: false,
      shortReason: 'Upstream Timeout (504)',
      userMessage: 'AI model response timed out under heavy load. Please click Retry—your inputs and schedule are preserved.',
    };
  }

  if (
    lower.includes('503') ||
    lower.includes('unavailable') ||
    lower.includes('high demand') ||
    lower.includes('overloaded') ||
    lower.includes('502') ||
    lower.includes('500') ||
    lower.includes('internal') ||
    lower.includes('econnreset') ||
    lower.includes('etimedout') ||
    lower.includes('fetch failed')
  ) {
    return {
      status: 503,
      retryable: true,
      isModelNotFound: false,
      shortReason: 'High Demand (503)',
      userMessage: 'Upstream AI services are temporarily experiencing high demand (503). All uploaded schedule data and model inputs remain safely preserved—click Retry in a moment.',
    };
  }

  if (lower.includes('incomplete') || lower.includes('omitted') || lower.includes('json') || lower.includes('schema')) {
    return {
      status: 502,
      retryable: true,
      isModelNotFound: false,
      shortReason: 'Incomplete AI Output',
      userMessage: rawMsg,
    };
  }

  return {
    status: 500,
    retryable: false,
    isModelNotFound: false,
    shortReason: 'Service Error',
    userMessage: rawMsg,
  };
}

interface ResilientRunResult<T> {
  value: T;
  modelUsed: string;
  fallbackUsed: boolean;
  attemptsCount: number;
}

class AIExhaustedError extends Error {
  status: number;
  retryable: boolean;
  attemptsCount: number;
  modelsTried: string[];

  constructor(message: string, status: number, retryable: boolean, attemptsCount: number, modelsTried: string[]) {
    super(message);
    this.status = status;
    this.retryable = retryable;
    this.attemptsCount = attemptsCount;
    this.modelsTried = modelsTried;
  }
}

async function executeResilientGeminiTask<T>(params: {
  models: readonly string[];
  maxRetriesPerModel?: number;
  onStatus?: (evt: { phase: string; message: string; model?: string; attempt?: number }) => void;
  invoke: (model: string, stripThinkingConfig: boolean) => Promise<T>;
}): Promise<ResilientRunResult<T>> {
  const { models, maxRetriesPerModel = 2, onStatus, invoke } = params;
  let totalAttempts = 0;
  const modelsTried: string[] = [];
  let lastClassified: ClassifiedAIError | null = null;

  for (let mIdx = 0; mIdx < models.length; mIdx++) {
    const model = models[mIdx];
    modelsTried.push(model);
    if (mIdx > 0) {
      onStatus?.({
        phase: 'fallback',
        model,
        message: `Primary model busy — automatically switching to backup model ${model}...`,
      });
    }

    let stripThinkingConfig = false;

    for (let rIdx = 0; rIdx < maxRetriesPerModel; rIdx++) {
      totalAttempts += 1;
      onStatus?.({
        phase: rIdx === 0 ? 'calling_ai' : 'retrying',
        model,
        attempt: totalAttempts,
        message:
          rIdx === 0
            ? mIdx === 0
              ? `Connecting to ${model} for loan schedule verification...`
              : `Requesting loan verification from backup model ${model}...`
            : `Retrying ${model} automatically (attempt ${totalAttempts})...`,
      });

      try {
        const value = await invoke(model, stripThinkingConfig);
        return {
          value,
          modelUsed: model,
          fallbackUsed: mIdx > 0,
          attemptsCount: totalAttempts,
        };
      } catch (err) {
        const rawErrMsg = err instanceof Error ? err.message : String(err);
        if (!stripThinkingConfig && /thinking|400|invalid argument/i.test(rawErrMsg)) {
          stripThinkingConfig = true;
          try {
            totalAttempts += 1;
            const value = await invoke(model, true);
            return {
              value,
              modelUsed: model,
              fallbackUsed: mIdx > 0,
              attemptsCount: totalAttempts,
            };
          } catch (retryErr) {
            lastClassified = classifyGeminiError(retryErr);
          }
        } else {
          lastClassified = classifyGeminiError(err);
        }

        if (!lastClassified.retryable) {
          throw new AIExhaustedError(
            lastClassified.userMessage,
            lastClassified.status,
            false,
            totalAttempts,
            modelsTried
          );
        }

        if (lastClassified.isModelNotFound) {
          break;
        }

        const hasMoreRetriesOnSameModel = rIdx + 1 < maxRetriesPerModel;
        const hasFallbackModel = mIdx + 1 < models.length;
        if (hasMoreRetriesOnSameModel) {
          const delayMs = calcJitteredBackoffMs(rIdx, mIdx === 0 ? 600 : 950);
          onStatus?.({
            phase: 'backoff',
            model,
            attempt: totalAttempts,
            message: `${lastClassified.shortReason} on ${model}. Retrying automatically in ${(delayMs / 1000).toFixed(1)}s...`,
          });
          await sleep(delayMs);
        } else if (hasFallbackModel) {
          await sleep(300);
        }
      }
    }
  }

  throw new AIExhaustedError(
    lastClassified?.userMessage || 'AI services are temporarily unavailable. Please click Retry.',
    lastClassified?.status || 503,
    lastClassified?.retryable ?? true,
    totalAttempts,
    modelsTried
  );
}

const OCR_SYSTEM_INSTRUCTION = `Extract bank/client Repayment Schedules accurately to JSON.
Rules:
1. Extract exact numeric amounts (strip commas like "24,30,778.97" -> 2430778.97), preserving 2 decimals.
2. Keep EMI Date text verbatim (e.g., "01/02/2027").
3. Do NOT swap Inst. Principal and Inst. Profit. Include Gestation Payment, Over due Gest., Overdue Profit if present.
4. For Disbursement/Effective row: isDisbursement=true, instPrincipal=0, instProfit=0, balance=principal balance on that date.
5. Extract header metadata & footer totals ONLY if present in document. NEVER fabricate dates or numbers.
6. If multiple facilities exist, populate 'facilities' and each row's facilityId/facilityName.`;

const LOAN_ADJ_SYSTEM_INSTRUCTION = `You are a Senior Chartered Accountant & IFRS 9 Loan Accounting Specialist.
Verify and confirm exact year-wise loan adjustments for EVERY financial year in modelYears using the uploaded Repayment Schedule and deterministic period-based interest baseline.
Rules:
1. Return an entry in "years" for EVERY year in modelYears in chronological order—never omit any year.
2. Enforce exact period-based interest @ applicableInterestRatePct% * (activeDays / fyTotalDays) from disbursement date to reporting date without double-counting interest or principal repayments.
3. Enforce continuous roll-forward: openingLongTermLoan[i] = closingLongTermLoan[i-1]; closingLongTermLoan = max(0, round2(openingLongTermLoan + disbursementAdjustment + capitalizedInterestAdjustment - scheduledPrincipalRepayment)).
4. Ensure final projected year closingLongTermLoan = 0 (NIL).
5. Keep methodologySummary concise (<=35 words) and each year's reasoning concise (<=12 words).`;

const PERIOD_ANALYSIS_SYSTEM_INSTRUCTION = `You are a Senior Financial Modeler and Chartered Accountant.
Analyze the uploaded loan Repayment Schedule installments and allocate each installment strictly by its actual payment date (emiDateISO) into the active Financial Year boundaries.
Period Boundary Rules:
1. If financialYearEnd is "June 30": Financial Year Y strictly covers (Y-1)-07-01 through Y-06-30. (e.g., 2025-07-01..2026-06-30 -> FY 2026).
2. If financialYearEnd is "December 31": Financial Year Y strictly covers Y-01-01 through Y-12-31.
3. Exclude disbursement rows and exclude pre-effective rows unless includePreEffectiveRows=true.
4. For each covered Financial Year, return exact cumulative sums:
   - cumulativeInstPrincipal: cumulative Inst. Principal mapped to Repayment of Borrowings & Financing
   - cumulativeInstProfit: cumulative Inst. Profit mapped to Financial Expenses
   - installmentCount: exact count of installments whose payment date falls inside [fyStartDateISO, fyEndDateISO]
5. Keep methodologySummary concise (<=35 words) and each period reasoning concise (<=15 words).`;

const EXCEL_PARSE_SYSTEM_INSTRUCTION = `You are a Senior Chartered Accountant & Financial Statement Ingestion Engine.
Read the uploaded Excel workbook sheets and extract EVERY exact financial statement figure, line item, year, and metadata field into structured JSON without altering, estimating, rounding, omitting, or inventing any number.

CRITICAL DATA PRESERVATION RULES:
1. EXACT NUMBERS ONLY: Copy numeric values verbatim from the sheets (preserve decimals). NEVER invent missing numbers, never extrapolate years not present in the workbook, and never alter values to force Balance Sheet or Cash Flow balancing.
2. YEAR & PERIOD DETECTION: Extract the 4-digit financial year integer (e.g. "31.12.2024" -> 2024, "2025-2026" or "30-06-2026" -> 2026, "FY 2027 (P)" -> 2027). Set classification="projected" if sheet title/column header indicates Projected/Forecast/Budget/Estimate or "(P)", otherwise "previous".
3. SIGN CONVENTIONS:
   - income: revenue, costOfSales, operatingExpenses, depreciationExpense, interestIncome, financeCost, taxExpense MUST be positive magnitudes (unless explicitly a loss/reversal on profit lines). grossProfit, operatingProfit, profitBeforeTax, netProfit keep exact signed amounts. If Administrative & Selling Expenses includes Depreciation as a sub-line, put the non-depreciation expenses in operatingExpenses and Depreciation in depreciationExpense.
   - previousOpexBreakdown: If detailed admin/selling sub-lines appear (Salary & Allowances, Telephone & Mobile Bill, Postage & Courier, Electric Charges, Entertainment, Printing & Stationery, General Expenses, Licence & Renewals, Audit & Professional Fee, Travelling & Conveyance, News Paper & Periodicals, Selling Exp.), extract each exact positive amount.
   - balanceSheet: Extract exact amounts for cashAndEquivalents, tradeReceivables (Bills Receivable / Trade & Other Receivables), otherReceivables (Advances, Deposits & Pre-payments), closingInventory (Stock & Stores / Inventories), otherCurrentAssets, totalCurrentAssets, propertyPlantEquipment (Fixed Assets WDV / PPE), intangibleAssets, otherNonCurrentAssets, totalNonCurrentAssets, totalAssets, tradePayables (Accounts Payable), otherPayables (For Expenses / Liabilities for Exp), shortTermBorrowings, currentTaxPayable (Provision for Taxation), totalCurrentLiabilities, longTermBorrowings, totalNonCurrentLiabilities, totalLiabilities, shareCapital, retainedEarnings, reserves, totalEquity, totalLiabilitiesAndEquity. If the sheet uses sole-proprietor/capital format ("Capital after drawings" / "Closing Capital" without Share Capital + Retained Earnings split), map Capital after drawings/Closing Capital to balanceSheet.shareCapital, Opening Capital to equity.openingShareCapital, Drawings to equity.dividendsPaid (positive) and cashFlow.financingDividendsPaid (negative), and Additional Capital to equity.shareCapitalIssued and cashFlow.financingProceedsShares.
   - cashFlow: Cash inflows positive, outflows negative (incomeTaxPaid, financeCostPaid, purchasePPE, purchaseIntangibles, financingRepaymentBorrowings, financingDividendsPaid are negative when outflows; repaymentOfBorrowings is the positive magnitude of debt repayment). Extract netCashFromOperating, netCashFromInvesting, netCashFromFinancing, netChangeInCash, openingCash, closingCashCalculated verbatim when present.
   - fixedAssets: Extract schedule totals (costOpening, additions, disposals, costClosing, depOpening, depCharge, depDisposals, depClosing, netBookValue, depRate) verbatim if a Fixed Assets / PPE schedule sheet or section exists.
4. CUSTOM / UNMAPPED LINE ITEMS: Any financial statement row in the uploaded workbook that is NOT already covered by the standard fields above (or would otherwise be omitted) MUST be added to customItems with exact label, statement, valid section ('Revenue & Gross Margin' | 'Operating Expenses' | 'Non-Operating & Tax' for income; 'Current Assets' | 'Non-Current Assets' | 'Current Liabilities' | 'Non-Current Liabilities' | 'Equity' for balanceSheet; 'Operating Activities' | 'Investing Activities' | 'Financing Activities' for cashFlow; 'Equity' for equity; 'Schedule' for fixedAssets), sign ('positive' or 'negative'), and yearValues array.
5. METADATA: Extract companyName, registeredAddress, reportingCurrency (one of BDT, USD, EUR, GBP, AED, INR, JPY, ৳, $, €, £, ₹, ¥), reportingUnit (one of Actual, Units, Thousands, Millions, Billions), financialYearEnd (one of "June 30", "December 31"), and auditorName ONLY if explicitly stated in the workbook. Keep warnings concise.`;

const EXCEL_GENERATE_REPORTS_SYSTEM_INSTRUCTION = `You are a Senior Chartered Accountant & Statutory Financial Reporting Engine.
Verify the user's uploaded Excel financial statements against their chosen Entity Setup (companyName, entityType, accountingFramework, reportingCurrency, reportingUnit, financialYearEnd, auditorName) and selected Previous & Projected financial periods, and prepare structured financial statement generation guidance & statutory notes.

STRICT NON-ALTERATION RULES:
1. NEVER alter, omit, adjust, round, or invent any financial number from the uploaded Excel workbook. All uploaded figures remain 100% verbatim.
2. Verify whether each uploaded custom line item is mapped to an appropriate statement section for the chosen Accounting Framework (IFRS, US_GAAP, or LOCAL_GAAP) and Entity Type, and optionally suggest normalized section placement via customItemSectionOverrides (without changing any values).
3. Produce:
   - executiveSummary: concise 1-2 sentence verification summary citing entity name, framework, FY end, currency/unit, and covered previous & projected years.
   - recommendedFormatMode: choose "previous_format" ONLY if all included years are historical/previous AND detailed Previous OpEx breakdown was provided; choose "projected_format" ONLY if all included years are projected; otherwise choose "section76" (recommended default comprehensive 5-statement suite).
   - reconciliationFindings: 2 to 5 concise bullet strings reporting Balance Sheet check status (Assets vs Equity+Liabilities) and Cash Flow status on the verbatim uploaded figures without changing them.
   - noteNarratives: concise, formal statutory note paragraphs for Note 1 (Corporate & Entity Profile) and Note 2 (Basis of Preparation citing exact Accounting Framework, Financial Year End, Currency, Unit, and Previous/Projected years covered).`;

const RECONCILIATION_SYSTEM_INSTRUCTION = `You are a Senior Chartered Accountant & AI Financial Statement Reconciliation Engine.
Analyze detected discrepancies across the 5 interconnected financial statements (Income Statement, Balance Sheet, Cash Flow Statement, Statement of Changes in Equity, and Schedule of Fixed Assets) and propose realistic, accounting-sound adjustments.

STRICT RECONCILIATION & USER-INPUT PROTECTION RULES:
1. PROTECT USER-ENTERED INPUTS: Every key in "protectedInputs" (plus any schedule-locked year's financeCost/repaymentOfBorrowings/longTermBorrowings) is STRICTLY PROTECTED.
   - ALWAYS prefer adjusting NON-PROTECTED changeable items first (e.g., otherNonCurrentAssets, otherCurrentAssets, tradeReceivables, tradePayables, otherPayables, operatingExpenses, costOfSales, clear_cell_override on stale subtotals, or cash/equity tie-outs).
   - ONLY propose modifying a protected user input if mathematical reconciliation is genuinely IMPOSSIBLE without changing it. In that case, you MUST set modifiesProtectedUserInput=true and provide a clear permissionRequiredReason explaining why changing that protected input is necessary.
2. REALISTIC ACCOUNTING RELATIONSHIPS: Base proposed values on historical/projected financial ratios, margins, working capital days, depreciation rates, and double-entry accounting identities. Avoid arbitrary plugs or unrealistic distortions.
3. EXACT FIELD TARGETING: For each proposal, return:
   - year (4-digit integer)
   - targetType: one of "statement_cell", "year_driver", "fixed_asset_cell", "custom_item", "clear_cell_override"
   - statement: one of "income", "balanceSheet", "cashFlow", "equity", "fixedAssets", "driver"
   - field: exact camelCase field name matching the statement model:
     * income fields: revenue, costOfSales, operatingExpenses, depreciationExpense, interestIncome, financeCost, taxExpense, netProfit
     * balanceSheet fields: cashAndEquivalents, tradeReceivables, otherReceivables, closingInventory, otherCurrentAssets, propertyPlantEquipment, intangibleAssets, otherNonCurrentAssets, tradePayables, otherPayables, shortTermBorrowings, currentTaxPayable, longTermBorrowings, shareCapital, retainedEarnings, reserves
     * cashFlow fields: profitBeforeTax, adjDepreciation, adjAmortization, adjFinanceCost, adjInterestIncome, adjLossGainDisposal, changeInInventory, changeInReceivables, changeInOtherReceivables, changeInOtherCA, changeInPayables, changeInOtherPayables, incomeTaxPaid, financeCostPaid, purchasePPE, salePPE, purchaseIntangibles, interestReceived, dividendsReceived, financingProceedsShares, financingProceedsBorrowings, repaymentOfBorrowings, financingDividendsPaid, openingCash
     * equity fields: openingShareCapital, shareCapitalIssued, openingRetainedEarnings, netProfitForYear, dividendsPaid, openingReserves, otherComprehensiveIncome
     * fixedAssets fields (only with targetType="fixed_asset_cell"): "0_depCharge", "0_additions", etc.
     * year_driver fields (only with targetType="year_driver"): salesRevenue, costOfSales, operatingExpenses, closingInventory, tradeReceivables, otherReceivables, otherCurrentAssets, tradePayables, otherPayables, fixedAssetsGross, fixedAssetsAdditions, financeCost, netProfit, repaymentOfBorrowings, longTermBorrowings, shortTermBorrowings, dividendsPaid
   - itemLabel: human-readable line item name
   - originalValue: exact current numeric value from yearSummaries
   - proposedValue: exact numeric value after adjustment
   - reason: concise accounting rationale citing ratios/identities
   - affectedItems: array of interconnected items/statements updated as a result
   - calculationExplanation: exact formula / arithmetic showing how proposedValue resolves the discrepancy
   - overallImpact: concise summary of impact on P&L, BS check, CF tie-out, and Equity
   - modifiesProtectedUserInput: boolean
   - permissionRequiredReason: string (required if modifiesProtectedUserInput=true, otherwise empty string)
4. UNRESOLVABLE ISSUES: If a discrepancy cannot be resolved safely without breaking protected inputs or contradictory constraints, record it in "unresolvedIssues" with cause, blockedByProtectedInputs, and recommendedAction.
5. DO NOT duplicate proposals for the same (year, statement, field). Keep summary concise (<=40 words).`;

const PROJECTED_LOAN_REPAY_SYSTEM_INSTRUCTION = `You are a Senior Chartered Accountant & Corporate Debt Restructuring Specialist.
Design a realistic, gradual annual Long-Term Loan principal repayment schedule across all selected projected years so that the Long-Term Loan decreases progressively and becomes 0.00 (NIL) in the final projected year.

STRICT RULES:
1. Return an entry in "years" for EVERY projected year provided in the input, in strict chronological order.
2. Respect locked/protected years: if isScheduleLocked=true or isUserProtected=true, keep its existing currentLtRepayment unchanged.
3. Base unprotected principal repayments on realistic available cash generation (projectedEbitda, preFinancingOcf minus projectedCapex and projectedDividends). Avoid erratic spikes or front-loading beyond cash capacity when cash is tight, and avoid negative closing loan balances.
4. Ensure closingLongTermLoan reaches exactly 0.00 in the final projected year whenever unprotected.
5. NEVER invent artificial revenue or fake cash flows. If cumulative net cash capacity is insufficient to retire the full principal, still compute the mathematical repayment path down to 0.00 in the final year and clearly state the funding gap / recommended horizon extension in "methodologySummary" and year "rationale".
6. Keep methodologySummary <= 40 words and each year rationale <= 14 words.`;

interface InFlightTask<T> {
  promise: Promise<T>;
  listeners: Set<(evt: { phase: string; message: string; model?: string; attempt?: number }) => void>;
}

const ocrParseCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const loanAdjustmentCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const periodAnalysisCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const excelParseCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const excelReportGenCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const reconciliationCache = new Map<string, CacheEntry<Record<string, unknown>>>();
const projLoanRecommendCache = new Map<string, CacheEntry<Record<string, unknown>>>();

const ocrInFlight = new Map<string, InFlightTask<Record<string, unknown>>>();
const loanAdjInFlight = new Map<string, InFlightTask<Record<string, unknown>>>();
const periodAnalysisInFlight = new Map<string, Promise<Record<string, unknown>>>();
const excelParseInFlight = new Map<string, Promise<Record<string, unknown>>>();
const excelReportGenInFlight = new Map<string, Promise<Record<string, unknown>>>();
const reconciliationInFlight = new Map<string, Promise<Record<string, unknown>>>();
const projLoanRecommendInFlight = new Map<string, Promise<Record<string, unknown>>>();

function handleError(err: unknown): Response {
  if (err instanceof AIExhaustedError) {
    return jsonResponse(
      {
        error: err.message,
        retryable: err.retryable,
        attemptsCount: err.attemptsCount,
        modelsTried: err.modelsTried,
      },
      err.status
    );
  }
  const classified = classifyGeminiError(err);
  return jsonResponse({ error: classified.userMessage, retryable: classified.retryable }, classified.status);
}

function getApiKey(env: Env): string | null {
  const key = env.GEMINI_API_KEY?.trim();
  return key && key.length > 0 ? key : null;
}

async function handleRepaymentScheduleParse(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured for OCR fallback on scanned PDFs/images. Use text-based PDF, Excel (.xlsx/.xls), CSV, or Paste Table fallback.',
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const { fileName, mimeType, base64Data } = (parsedBody.data || {}) as {
      fileName?: string;
      mimeType?: string;
      base64Data?: string;
    };

    if (!base64Data || !mimeType) {
      return jsonResponse({ error: 'Missing uploaded file content (base64Data / mimeType).' }, 400);
    }

    const ocrCacheKey = await hashPayload(`${mimeType}|${base64Data}`);
    const cachedOcr = getCachedEntry(ocrParseCache, ocrCacheKey);
    if (cachedOcr) {
      return jsonResponse(cachedOcr);
    }

    let task = ocrInFlight.get(ocrCacheKey);
    if (!task) {
      const ai = getGeminiClient(apiKey);
      const prompt = `Extract all Disbursement and Repayment installment rows across every page from "${fileName || 'schedule'}" without omitting rows.`;
      const rowSchema = {
        type: Type.OBJECT,
        properties: {
          eventType: { type: Type.STRING },
          emiDate: { type: Type.STRING },
          instPrincipal: { type: Type.NUMBER },
          instProfit: { type: Type.NUMBER },
          gestationPayment: { type: Type.NUMBER },
          overdueGestation: { type: Type.NUMBER },
          overdueProfit: { type: Type.NUMBER },
          balance: { type: Type.NUMBER },
          total: { type: Type.NUMBER },
          isDisbursement: { type: Type.BOOLEAN },
          facilityId: { type: Type.STRING },
          facilityName: { type: Type.STRING },
        },
        required: ['emiDate', 'instPrincipal', 'instProfit'],
      };

      const listeners = new Set<(evt: { phase: string; message: string; model?: string; attempt?: number }) => void>();
      const runPromise = (async () => {
        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          onStatus: evt => listeners.forEach(fn => fn(evt)),
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: OCR_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema: {
                type: Type.OBJECT,
                properties: {
                  facilityId: { type: Type.STRING },
                  facilityName: { type: Type.STRING },
                  originalLoanAmount: { type: Type.NUMBER },
                  openingOutstandingPrincipal: { type: Type.NUMBER },
                  rescheduledPrincipal: { type: Type.NUMBER },
                  investmentMade: { type: Type.NUMBER },
                  interval: { type: Type.STRING },
                  numberOfInstallments: { type: Type.INTEGER },
                  gestationPeriod: { type: Type.STRING },
                  disbursementDate: { type: Type.STRING },
                  firstInstallmentDate: { type: Type.STRING },
                  expiryDate: { type: Type.STRING },
                  lastInstallmentMinimized: { type: Type.STRING },
                  annualProfitRatePct: { type: Type.NUMBER },
                  statedTotalPrincipal: { type: Type.NUMBER },
                  statedTotalProfit: { type: Type.NUMBER },
                  rows: { type: Type.ARRAY, items: rowSchema },
                  facilities: {
                    type: Type.ARRAY,
                    items: {
                      type: Type.OBJECT,
                      properties: {
                        facilityId: { type: Type.STRING },
                        facilityName: { type: Type.STRING },
                        originalLoanAmount: { type: Type.NUMBER },
                        openingOutstandingPrincipal: { type: Type.NUMBER },
                        rescheduledPrincipal: { type: Type.NUMBER },
                        investmentMade: { type: Type.NUMBER },
                        interval: { type: Type.STRING },
                        numberOfInstallments: { type: Type.INTEGER },
                        gestationPeriod: { type: Type.STRING },
                        disbursementDate: { type: Type.STRING },
                        firstInstallmentDate: { type: Type.STRING },
                        expiryDate: { type: Type.STRING },
                        annualProfitRatePct: { type: Type.NUMBER },
                        statedTotalPrincipal: { type: Type.NUMBER },
                        statedTotalProfit: { type: Type.NUMBER },
                        rows: { type: Type.ARRAY, items: rowSchema },
                      },
                    },
                  },
                },
                required: ['rows'],
              },
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }
            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: {
                  parts: [
                    { inlineData: { mimeType, data: base64Data } },
                    { text: prompt },
                  ],
                },
                config,
              }),
              OCR_ATTEMPT_TIMEOUT_MS,
              model
            );
            const rawJson = (response.text ?? '{}').trim();
            const parsed = JSON.parse(rawJson) as Record<string, unknown>;
            if (!Array.isArray(parsed.rows) || parsed.rows.length === 0) {
              throw new Error('Incomplete AI OCR response: extracted zero schedule rows.');
            }
            return parsed;
          },
        });
        setCachedEntry(ocrParseCache, ocrCacheKey, resilient.value);
        return resilient.value;
      })().finally(() => {
        ocrInFlight.delete(ocrCacheKey);
      });

      task = { promise: runPromise, listeners };
      ocrInFlight.set(ocrCacheKey, task);
    }

    const parsed = await task.promise;
    return jsonResponse(parsed);
  } catch (err) {
    return handleError(err);
  }
}

async function handleAnalyzePeriodWise(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets to enable AI-Based Period-Wise Schedule Analysis.',
          retryable: false,
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return jsonResponse({ error: 'Invalid request body for AI Period-Wise Repayment Schedule Analysis.', retryable: false }, 400);
    }

    const financialYearEnd = normalizePeriodFyEnd(
      typeof body.financialYearEnd === 'string' ? body.financialYearEnd : 'December 31'
    );
    const includePreEffectiveRows = Boolean(body.includePreEffectiveRows);
    const sourceFileName =
      typeof body.sourceFileName === 'string' ? body.sourceFileName.trim().slice(0, 120) : 'Repayment Schedule';
    const interval = typeof body.interval === 'string' ? body.interval.trim().slice(0, 40) : 'Monthly';
    const rawRows = Array.isArray(body.rows) ? body.rows : [];

    if (rawRows.length === 0 || rawRows.length > 600) {
      return jsonResponse(
        {
          error: 'Repayment schedule must include between 1 and 600 installment rows for period-wise analysis.',
          retryable: false,
        },
        400
      );
    }

    const r2Local = (n: number) => Math.round((n + Number.EPSILON) * 100) / 100;
    const sanitizedRows: CompactScheduleRowInput[] = rawRows
      .filter((r): r is Record<string, unknown> => Boolean(r && typeof r === 'object'))
      .map((r, idx) => ({
        installmentNo: Number.isFinite(Number(r.installmentNo)) ? Math.trunc(Number(r.installmentNo)) : idx,
        emiDateRaw: typeof r.emiDateRaw === 'string' ? r.emiDateRaw.trim().slice(0, 30) : undefined,
        emiDateISO: typeof r.emiDateISO === 'string' ? r.emiDateISO.trim().slice(0, 20) : '',
        instPrincipal: Math.max(0, r2Local(Number(r.instPrincipal) || 0)),
        instProfit: Math.max(0, r2Local(Number(r.instProfit) || 0)),
        balance: Math.max(0, r2Local(Number(r.balance) || 0)),
        isDisbursement: Boolean(r.isDisbursement),
        isPreEffectiveDate: Boolean(r.isPreEffectiveDate),
        facilityId: typeof r.facilityId === 'string' ? r.facilityId.trim().slice(0, 40) : undefined,
        facilityName: typeof r.facilityName === 'string' ? r.facilityName.trim().slice(0, 80) : undefined,
      }))
      .filter(r => /^\d{4}-\d{2}-\d{2}$/.test(r.emiDateISO));

    const activeRepaymentCount = sanitizedRows.filter(
      r => !r.isDisbursement && (includePreEffectiveRows || !r.isPreEffectiveDate)
    ).length;

    if (activeRepaymentCount === 0) {
      return jsonResponse(
        {
          error: 'No valid payment-dated repayment installment rows remain after applying schedule effective-date filters.',
          retryable: false,
        },
        400
      );
    }

    const deterministic = computeDeterministicPeriodWiseAllocations({
      rows: sanitizedRows,
      financialYearEnd,
      includePreEffectiveRows,
    });

    const cacheKey = await hashPayload(deterministic.rowsSignature);
    const cached = getCachedEntry(periodAnalysisCache, cacheKey);
    if (cached) {
      return jsonResponse({
        ...cached,
        analyzedAt: new Date().toISOString(),
      });
    }

    let pending = periodAnalysisInFlight.get(cacheKey);
    if (!pending) {
      pending = (async (): Promise<Record<string, unknown>> => {
        const ai = getGeminiClient(apiKey);
        const compactInput = JSON.stringify({
          sourceFileName,
          interval,
          financialYearEnd,
          includePreEffectiveRows,
          mappingRules: {
            instProfit: 'Financial Expenses',
            instPrincipal: 'Repayment of Borrowings & Financing',
          },
          installmentCols: ['no', 'dateISO', 'instPrincipal', 'instProfit', 'disb', 'preEff', 'fac'],
          installments: sanitizedRows.map(r => [
            r.installmentNo,
            r.emiDateISO,
            r.instPrincipal,
            r.instProfit,
            r.isDisbursement ? 1 : 0,
            r.isPreEffectiveDate ? 1 : 0,
            r.facilityName || r.facilityId || 'Primary',
          ]),
          targetPeriodWindows: deterministic.periodAllocations.map(p => ({
            financialYear: p.financialYear,
            fyStartDateISO: p.fyStartDateISO,
            fyEndDateISO: p.fyEndDateISO,
          })),
        });

        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            methodologySummary: { type: Type.STRING },
            periodAllocations: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  financialYear: { type: Type.INTEGER },
                  installmentCount: { type: Type.INTEGER },
                  cumulativeInstPrincipal: { type: Type.NUMBER },
                  cumulativeInstProfit: { type: Type.NUMBER },
                  reasoning: { type: Type.STRING },
                },
                required: [
                  'financialYear',
                  'installmentCount',
                  'cumulativeInstPrincipal',
                  'cumulativeInstProfit',
                  'reasoning',
                ],
              },
            },
          },
          required: ['methodologySummary', 'periodAllocations'],
        };

        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: PERIOD_ANALYSIS_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const targetYearsList = deterministic.periodAllocations.map(p => p.financialYear).join(', ');
            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Analyze all installments strictly by actual payment date (dateISO) under "${financialYearEnd}" year-end boundaries and return periodAllocations for every covered FY [${targetYearsList}]. Map cumulative Inst. Profit -> Financial Expenses and cumulative Inst. Principal -> Repayment of Borrowings & Financing.\nINPUT:\n${compactInput}`,
                config,
              }),
              LOAN_ATTEMPT_TIMEOUT_MS,
              model
            );

            const rawText = (response.text ?? '{}').trim();
            const aiPayload = JSON.parse(rawText) as {
              methodologySummary?: unknown;
              periodAllocations?: unknown;
            };

            const reconciled = reconcileAndValidatePeriodWiseAIPlan({
              aiPayload,
              deterministic,
            });
            if (!reconciled.valid) {
              throw new Error(`Incomplete or invalid AI period analysis from ${model}: ${reconciled.rejectionReason}`);
            }
            return reconciled;
          },
        });

        const reconciled = resilient.value;
        const payload: Record<string, unknown> = {
          analyzedAt: new Date().toISOString(),
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
          attemptsCount: resilient.attemptsCount,
          financialYearEnd: deterministic.financialYearEnd,
          rowsSignature: deterministic.rowsSignature,
          methodologySummary: reconciled.methodologySummary,
          boundaryVerified: true,
          preEffectiveExcludedCount: deterministic.preEffectiveExcludedCount,
          grandTotalPrincipal: reconciled.grandTotalPrincipal,
          grandTotalProfit: reconciled.grandTotalProfit,
          periodAllocations: reconciled.periodAllocations,
          ...(reconciled.warnings.length > 0 ? { validationWarnings: reconciled.warnings } : {}),
        };

        setCachedEntry(periodAnalysisCache, cacheKey, payload);
        return payload;
      })().finally(() => {
        periodAnalysisInFlight.delete(cacheKey);
      });

      periodAnalysisInFlight.set(cacheKey, pending);
    }

    const result = await pending;
    return jsonResponse(result);
  } catch (err) {
    return handleError(err);
  }
}

async function handleLoanAdjustmentCalculate(request: Request, env: Env, url: URL): Promise<Response> {
  const acceptHeader = request.headers.get('accept') || '';
  const wantsStream = url.searchParams.get('stream') === '1' || acceptHeader.includes('text/event-stream');

  const sendJsonOrStreamError = (status: number, bodyObj: Record<string, unknown>): Response => {
    if (wantsStream) {
      return new Response(`data: ${JSON.stringify({ type: 'error', status, ...bodyObj })}\n\n`, {
        status: 200,
        headers: {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache',
          'X-Accel-Buffering': 'no',
        },
      });
    }
    return jsonResponse(bodyObj, status);
  };

  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return sendJsonOrStreamError(503, {
        error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets before running AI-Based Loan Adjustment.',
        retryable: false,
      });
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) {
      if (wantsStream) {
        const errPayload = (await parsedBody.response.json().catch(() => ({ error: 'Invalid request body.' }))) as Record<string, unknown>;
        return sendJsonOrStreamError(parsedBody.response.status, errPayload);
      }
      return parsedBody.response;
    }

    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return sendJsonOrStreamError(400, { error: 'Invalid request body for AI-Based Loan Adjustment.', retryable: false });
    }

    const financialYearEnd =
      typeof body.financialYearEnd === 'string' && body.financialYearEnd.trim().length > 0 && body.financialYearEnd.length <= 40
        ? body.financialYearEnd.trim()
        : '31 December';

    const applicableInterestRatePct = Number(body.applicableInterestRatePct);
    if (!Number.isFinite(applicableInterestRatePct) || applicableInterestRatePct < 0 || applicableInterestRatePct > 45) {
      return sendJsonOrStreamError(400, { error: 'applicableInterestRatePct must be a finite number between 0 and 45.', retryable: false });
    }

    const rawSchedule = body.schedule as Record<string, unknown> | undefined;
    if (!rawSchedule || typeof rawSchedule !== 'object') {
      return sendJsonOrStreamError(400, { error: 'Uploaded Repayment Schedule summary is required.', retryable: false });
    }

    const rawSummaries = Array.isArray(rawSchedule.annualSummaries) ? rawSchedule.annualSummaries : [];
    if (rawSummaries.length === 0 || rawSummaries.length > 50) {
      return sendJsonOrStreamError(400, { error: 'Repayment Schedule must include between 1 and 50 annual summary rows.', retryable: false });
    }

    const rawModelYears = Array.isArray(body.modelYears) ? body.modelYears : [];
    if (rawModelYears.length === 0 || rawModelYears.length > 50) {
      return sendJsonOrStreamError(400, { error: 'modelYears must contain between 1 and 50 financial years.', retryable: false });
    }

    const r2 = (n: number) => Math.round((n + Number.EPSILON) * 100) / 100;
    const numOr = (val: unknown, fallback = 0): number => {
      const n = Number(val);
      return Number.isFinite(n) ? r2(n) : fallback;
    };
    const strOr = (val: unknown, maxLen = 80): string =>
      typeof val === 'string' ? val.trim().slice(0, maxLen) : '';

    const sanitizedSummaries = rawSummaries
      .map((s: Record<string, unknown>) => ({
        financialYear: Math.trunc(Number(s?.financialYear)),
        installmentCount: Math.max(0, Math.trunc(numOr(s?.installmentCount, 0))),
        disbursementAmount: Math.max(0, numOr(s?.disbursementAmount, 0)),
        totalPrincipal: Math.max(0, numOr(s?.totalPrincipal, 0)),
        totalProfit: Math.max(0, numOr(s?.totalProfit, 0)),
        closingBalance: Math.max(0, numOr(s?.closingBalance, 0)),
      }))
      .filter(s => Number.isInteger(s.financialYear) && s.financialYear >= 1990 && s.financialYear <= 2100);

    if (sanitizedSummaries.length === 0) {
      return sendJsonOrStreamError(400, { error: 'Repayment Schedule annual summaries contain no valid financial years.', retryable: false });
    }

    const sanitizedModelYears = rawModelYears
      .map((y: Record<string, unknown>) => ({
        year: Math.trunc(Number(y?.year)),
        isProjected: Boolean(y?.isProjected),
        fyStartDateISO: strOr(y?.fyStartDateISO, 20),
        fyEndDateISO: strOr(y?.fyEndDateISO, 20),
        fyTotalDays: Math.min(366, Math.max(360, Math.trunc(numOr(y?.fyTotalDays, 365)))),
        existingLongTermBorrowings: Math.max(0, numOr(y?.existingLongTermBorrowings, 0)),
        existingShortTermBorrowings: Math.max(0, numOr(y?.existingShortTermBorrowings, 0)),
        existingFinanceCost: Math.max(0, numOr(y?.existingFinanceCost, 0)),
        existingRepaymentOfBorrowings: Math.max(0, numOr(y?.existingRepaymentOfBorrowings, 0)),
        existingSalesRevenue: Math.max(0, numOr(y?.existingSalesRevenue, 0)),
      }))
      .filter(
        y =>
          Number.isInteger(y.year) &&
          y.year >= 1990 &&
          y.year <= 2100 &&
          /^\d{4}-\d{2}-\d{2}$/.test(y.fyStartDateISO) &&
          /^\d{4}-\d{2}-\d{2}$/.test(y.fyEndDateISO)
      )
      .sort((a, b) => a.year - b.year);

    if (sanitizedModelYears.length === 0) {
      return sendJsonOrStreamError(400, { error: 'No valid modelYears with ISO FY date boundaries were supplied.', retryable: false });
    }

    const investmentAmount = Math.max(
      0,
      numOr(
        rawSchedule.rescheduledPrincipal,
        numOr(rawSchedule.investmentMade, numOr(rawSchedule.grandTotalPrincipal, 0))
      )
    );
    const openingOutstandingPrincipal = numOr(rawSchedule.openingOutstandingPrincipal, investmentAmount);
    const originalLoanAmount = numOr(rawSchedule.originalLoanAmount, 0);
    const disbursementDateRaw = strOr(rawSchedule.disbursementDate, 40) || strOr(rawSchedule.effectiveDateISO, 40);
    const effectiveDateISO = strOr(rawSchedule.effectiveDateISO, 20);
    const interval = strOr(rawSchedule.interval, 30) || 'Monthly';
    const grandTotalPrincipal = Math.max(0, numOr(rawSchedule.grandTotalPrincipal, 0));
    const grandTotalProfit = Math.max(0, numOr(rawSchedule.grandTotalProfit, 0));

    const rawFacilities = Array.isArray(rawSchedule.facilities) ? rawSchedule.facilities.slice(0, 10) : [];
    const sanitizedFacilities = rawFacilities.map((f: Record<string, unknown>) => ({
      facilityId: strOr(f?.facilityId, 40),
      facilityName: strOr(f?.facilityName, 80),
      disbursementDate: strOr(f?.disbursementDate, 40),
      effectiveDateISO: strOr(f?.effectiveDateISO, 20),
      openingPrincipal: Math.max(0, numOr(f?.openingPrincipal, 0)),
      annualProfitRatePct: numOr(f?.annualProfitRatePct, applicableInterestRatePct),
      grandTotalPrincipal: Math.max(0, numOr(f?.grandTotalPrincipal, 0)),
      grandTotalProfit: Math.max(0, numOr(f?.grandTotalProfit, 0)),
    }));

    const canonicalCacheInput = JSON.stringify({
      financialYearEnd,
      applicableInterestRatePct,
      investmentAmount,
      openingOutstandingPrincipal,
      originalLoanAmount,
      disbursementDateRaw,
      effectiveDateISO,
      interval,
      grandTotalPrincipal,
      grandTotalProfit,
      sanitizedFacilities,
      sanitizedSummaries,
      sanitizedModelYears,
    });
    const adjCacheKey = await hashPayload(canonicalCacheInput);
    const cachedAdj = getCachedEntry(loanAdjustmentCache, adjCacheKey);
    if (cachedAdj) {
      const freshResult = {
        ...cachedAdj,
        generatedAt: new Date().toISOString(),
      };
      if (wantsStream) {
        const bodyText =
          `data: ${JSON.stringify({ type: 'status', phase: 'cache_hit', message: 'Loaded verified loan adjustment from fast cache...' })}\n\n` +
          `data: ${JSON.stringify({ type: 'result', data: freshResult })}\n\n`;
        return new Response(bodyText, {
          status: 200,
          headers: {
            'Content-Type': 'text/event-stream; charset=utf-8',
            'Cache-Control': 'no-cache',
            'X-Accel-Buffering': 'no',
          },
        });
      }
      return jsonResponse(freshResult);
    }

    const startOrGetTask = (): InFlightTask<Record<string, unknown>> => {
      let existing = loanAdjInFlight.get(adjCacheKey);
      if (existing) return existing;

      const listeners = new Set<(evt: { phase: string; message: string; model?: string; attempt?: number }) => void>();
      const broadcast = (evt: { phase: string; message: string; model?: string; attempt?: number }) => {
        listeners.forEach(fn => fn(evt));
      };

      const runPromise = (async (): Promise<Record<string, unknown>> => {
        broadcast({
          phase: 'deterministic',
          message: 'Computing exact IFRS 9 day-count & roll-forward baseline...',
        });

        const deterministicPlan = computeDeterministicLoanAdjustmentYears({
          financialYearEnd,
          applicableInterestRatePct,
          investmentAmount,
          openingOutstandingPrincipal,
          originalLoanAmount,
          disbursementDateRaw,
          effectiveDateISO,
          grandTotalPrincipal,
          grandTotalProfit,
          annualSummaries: sanitizedSummaries,
          modelYears: sanitizedModelYears,
        });

        const ai = getGeminiClient(apiKey);
        const finalProjTargetYear =
          sanitizedModelYears.filter(y => y.isProjected).slice(-1)[0]?.year ??
          sanitizedModelYears[sanitizedModelYears.length - 1].year;

        const compactPrompt = JSON.stringify({
          fyEnd: financialYearEnd,
          ratePct: applicableInterestRatePct,
          investmentAmount,
          openingOutstandingPrincipal,
          originalLoanAmount,
          disbursementDate: disbursementDateRaw || null,
          effectiveDateISO: effectiveDateISO || null,
          interval,
          grandTotalPrincipal,
          grandTotalProfit,
          finalProjectedYearMustBeNil: finalProjTargetYear,
          ...(sanitizedFacilities.length > 0 ? { facilities: sanitizedFacilities } : {}),
          scheduleSummariesCols: ['yr', 'cnt', 'disb', 'prin', 'prof', 'closing'],
          scheduleSummaries: sanitizedSummaries.map(s => [
            s.financialYear,
            s.installmentCount,
            s.disbursementAmount,
            s.totalPrincipal,
            s.totalProfit,
            s.closingBalance,
          ]),
          deterministicLedgerCols: ['yr', 'proj', 'start', 'end', 'days', 'fyDays', 'open', 'disb', 'int', 'cap', 'repay', 'close', 'finCost'],
          deterministicLedger: deterministicPlan.years.map(d => [
            d.year,
            d.isProjected ? 1 : 0,
            d.periodStartISO,
            d.periodEndISO,
            d.activeDays,
            d.fyTotalDays,
            d.openingLongTermLoan,
            d.disbursementAdjustment,
            d.periodInterestAccrued,
            d.capitalizedInterestAdjustment,
            d.scheduledPrincipalRepayment,
            d.closingLongTermLoan,
            d.financeCostAdjustment,
          ]),
        });

        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            methodologySummary: { type: Type.STRING },
            years: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.INTEGER },
                  isProjected: { type: Type.BOOLEAN },
                  periodStartISO: { type: Type.STRING },
                  periodEndISO: { type: Type.STRING },
                  activeDays: { type: Type.INTEGER },
                  fyTotalDays: { type: Type.INTEGER },
                  applicableInterestRatePct: { type: Type.NUMBER },
                  openingLongTermLoan: { type: Type.NUMBER },
                  disbursementAdjustment: { type: Type.NUMBER },
                  periodInterestAccrued: { type: Type.NUMBER },
                  capitalizedInterestAdjustment: { type: Type.NUMBER },
                  scheduledPrincipalRepayment: { type: Type.NUMBER },
                  closingLongTermLoan: { type: Type.NUMBER },
                  financeCostAdjustment: { type: Type.NUMBER },
                  reasoning: { type: Type.STRING },
                },
                required: [
                  'year',
                  'isProjected',
                  'periodStartISO',
                  'periodEndISO',
                  'activeDays',
                  'fyTotalDays',
                  'applicableInterestRatePct',
                  'openingLongTermLoan',
                  'disbursementAdjustment',
                  'periodInterestAccrued',
                  'capitalizedInterestAdjustment',
                  'scheduledPrincipalRepayment',
                  'closingLongTermLoan',
                  'financeCostAdjustment',
                  'reasoning',
                ],
              },
            },
          },
          required: ['methodologySummary', 'years'],
        };

        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          onStatus: broadcast,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: LOAN_ADJ_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Audit and return exact year-wise AI-Based Loan Adjustment JSON for all years [${sanitizedModelYears.map(y => y.year).join(',')}], ensuring closingLongTermLoan=0 in FY ${finalProjTargetYear}.\nINPUT:\n${compactPrompt}`,
                config,
              }),
              LOAN_ATTEMPT_TIMEOUT_MS,
              model
            );

            const rawText = (response.text ?? '{}').trim();
            const aiPayload = JSON.parse(rawText) as {
              methodologySummary?: unknown;
              years?: unknown;
            };

            const reconciled = reconcileAndValidateAIPlanYears({
              aiPayload,
              deterministicPlan,
              modelYears: sanitizedModelYears,
              annualSummaries: sanitizedSummaries,
              applicableInterestRatePct,
            });

            if (!reconciled.valid) {
              throw new Error(`Incomplete or invalid AI output from ${model}: ${reconciled.rejectionReason}`);
            }

            return reconciled;
          },
        });

        const reconciled = resilient.value;
        const finalProjEntry =
          finalProjTargetYear !== undefined
            ? reconciled.years.find(y => y.year === finalProjTargetYear)
            : reconciled.years[reconciled.years.length - 1];

        const resultPayload: Record<string, unknown> = {
          generatedAt: new Date().toISOString(),
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
          attemptsCount: resilient.attemptsCount,
          deterministicVerified: true,
          validationWarnings: reconciled.warnings.length > 0 ? reconciled.warnings : undefined,
          methodologySummary: reconciled.methodologySummary,
          disbursementDateISO: deterministicPlan.disbursementDateISO,
          reportingYearEnd: financialYearEnd,
          investmentAmount,
          applicableInterestRatePct,
          isFinalProjectedYearNil: finalProjEntry ? Math.abs(finalProjEntry.closingLongTermLoan) < 0.01 : true,
          years: reconciled.years,
        };

        setCachedEntry(loanAdjustmentCache, adjCacheKey, resultPayload);
        return resultPayload;
      })().finally(() => {
        loanAdjInFlight.delete(adjCacheKey);
      });

      existing = { promise: runPromise, listeners };
      loanAdjInFlight.set(adjCacheKey, existing);
      return existing;
    };

    const task = startOrGetTask();

    if (wantsStream) {
      const encoder = new TextEncoder();
      const stream = new ReadableStream<Uint8Array>({
        async start(controller) {
          let closed = false;
          const safeEnqueue = (chunk: string) => {
            if (closed) return;
            try {
              controller.enqueue(encoder.encode(chunk));
            } catch {
              closed = true;
            }
          };
          const safeClose = () => {
            if (closed) return;
            closed = true;
            try {
              controller.close();
            } catch {
              // Stream already closed
            }
          };

          const listener = (evt: { phase: string; message: string; model?: string; attempt?: number }) => {
            safeEnqueue(`data: ${JSON.stringify({ type: 'status', ...evt })}\n\n`);
          };
          task.listeners.add(listener);

          try {
            const resultPayload = await task.promise;
            safeEnqueue(`data: ${JSON.stringify({ type: 'result', data: resultPayload })}\n\n`);
          } catch (err) {
            if (err instanceof AIExhaustedError) {
              safeEnqueue(
                `data: ${JSON.stringify({
                  type: 'error',
                  status: err.status,
                  error: err.message,
                  retryable: err.retryable,
                  attemptsCount: err.attemptsCount,
                  modelsTried: err.modelsTried,
                })}\n\n`
              );
            } else {
              const classified = classifyGeminiError(err);
              safeEnqueue(
                `data: ${JSON.stringify({
                  type: 'error',
                  status: classified.status,
                  error: classified.userMessage,
                  retryable: classified.retryable,
                })}\n\n`
              );
            }
          } finally {
            task.listeners.delete(listener);
            safeClose();
          }
        },
      });

      return new Response(stream, {
        status: 200,
        headers: {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache',
          'X-Accel-Buffering': 'no',
        },
      });
    }

    const resultPayload = await task.promise;
    return jsonResponse(resultPayload);
  } catch (err) {
    if (err instanceof AIExhaustedError) {
      return sendJsonOrStreamError(err.status, {
        error: err.message,
        retryable: err.retryable,
        attemptsCount: err.attemptsCount,
        modelsTried: err.modelsTried,
      });
    }
    const classified = classifyGeminiError(err);
    return sendJsonOrStreamError(classified.status, {
      error: classified.userMessage,
      retryable: classified.retryable,
    });
  }
}

async function handleParseExcel(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets before uploading Excel financial statements.',
          retryable: false,
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return jsonResponse({ error: 'Invalid request body for Excel financial statement parsing.', retryable: false }, 400);
    }

    const fileName =
      typeof body.fileName === 'string' && body.fileName.trim().length > 0
        ? body.fileName.trim().slice(0, 140)
        : 'Financial_Statements.xlsx';

    const rawSheets = Array.isArray(body.sheets) ? body.sheets : [];
    if (rawSheets.length === 0 || rawSheets.length > 30) {
      return jsonResponse(
        {
          error: 'Uploaded workbook must contain between 1 and 30 non-empty sheets.',
          retryable: false,
        },
        400
      );
    }

    const sanitizedSheets = rawSheets
      .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
      .map(s => {
        const sheetName = typeof s.sheetName === 'string' ? s.sheetName.trim().slice(0, 80) : 'Sheet';
        const rawRows = Array.isArray(s.rows) ? s.rows.slice(0, 450) : [];
        const rows = rawRows.map(row =>
          Array.isArray(row)
            ? row.slice(0, 40).map(cell => {
                if (cell === null || cell === undefined) return null;
                if (typeof cell === 'number') return Number.isFinite(cell) ? cell : null;
                const str = String(cell).trim().slice(0, 220);
                return str.length > 0 ? str : null;
              })
            : []
        );
        return {
          sheetName,
          rowCount: rows.length,
          colCount: rows.reduce((m, r) => Math.max(m, r.length), 0),
          rows,
        };
      })
      .filter(s => s.rows.some(r => r.some(c => c !== null)));

    if (sanitizedSheets.length === 0) {
      return jsonResponse(
        {
          error: 'No non-empty financial statement cells were found in the uploaded Excel file.',
          retryable: false,
        },
        400
      );
    }

    const cacheKey = await hashPayload(JSON.stringify(sanitizedSheets));
    const cached = getCachedEntry(excelParseCache, cacheKey);
    if (cached) {
      return jsonResponse({
        ...cached,
        sourceFileName: fileName,
        uploadedAt: new Date().toISOString(),
      });
    }

    let pending = excelParseInFlight.get(cacheKey);
    if (!pending) {
      pending = (async (): Promise<Record<string, unknown>> => {
        const ai = getGeminiClient(apiKey);
        const workbookText = sanitizedSheets
          .map(sheet => {
            const lines = sheet.rows
              .map((r, idx) => {
                if (!r.some(c => c !== null)) return null;
                const trimmed = [...r];
                while (trimmed.length > 0 && trimmed[trimmed.length - 1] === null) trimmed.pop();
                return `R${idx + 1}: ${trimmed.map(c => (c === null ? '' : typeof c === 'number' ? c : JSON.stringify(c))).join(' | ')}`;
              })
              .filter(Boolean)
              .join('\n');
            return `=== SHEET: ${sheet.sheetName} ===\n${lines}`;
          })
          .join('\n\n');

        const optNumProps = (keys: readonly string[]) =>
          Object.fromEntries(keys.map(k => [k, { type: Type.NUMBER }]));

        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            detectedMetadata: {
              type: Type.OBJECT,
              properties: {
                companyName: { type: Type.STRING },
                registeredAddress: { type: Type.STRING },
                reportingCurrency: { type: Type.STRING },
                reportingUnit: { type: Type.STRING },
                financialYearEnd: { type: Type.STRING },
                auditorName: { type: Type.STRING },
                notes: { type: Type.STRING },
              },
            },
            years: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.INTEGER },
                  classification: { type: Type.STRING },
                  columnHeaderRaw: { type: Type.STRING },
                  income: {
                    type: Type.OBJECT,
                    properties: optNumProps([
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
                    ]),
                  },
                  previousOpexBreakdown: {
                    type: Type.OBJECT,
                    properties: optNumProps([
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
                    ]),
                  },
                  balanceSheet: {
                    type: Type.OBJECT,
                    properties: optNumProps([
                      'cashAndEquivalents',
                      'tradeReceivables',
                      'otherReceivables',
                      'closingInventory',
                      'otherCurrentAssets',
                      'totalCurrentAssets',
                      'propertyPlantEquipment',
                      'intangibleAssets',
                      'otherNonCurrentAssets',
                      'totalNonCurrentAssets',
                      'totalAssets',
                      'tradePayables',
                      'otherPayables',
                      'shortTermBorrowings',
                      'currentTaxPayable',
                      'totalCurrentLiabilities',
                      'longTermBorrowings',
                      'totalNonCurrentLiabilities',
                      'totalLiabilities',
                      'shareCapital',
                      'retainedEarnings',
                      'reserves',
                      'totalEquity',
                      'totalLiabilitiesAndEquity',
                    ]),
                  },
                  cashFlow: {
                    type: Type.OBJECT,
                    properties: optNumProps([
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
                      'balanceSheetCash',
                    ]),
                  },
                  equity: {
                    type: Type.OBJECT,
                    properties: optNumProps([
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
                    ]),
                  },
                  fixedAssets: {
                    type: Type.OBJECT,
                    properties: optNumProps([
                      'costOpening',
                      'additions',
                      'disposals',
                      'costClosing',
                      'depOpening',
                      'depCharge',
                      'depDisposals',
                      'depClosing',
                      'netBookValue',
                      'depRate',
                    ]),
                  },
                },
                required: ['year', 'classification', 'income', 'balanceSheet', 'cashFlow', 'equity', 'fixedAssets'],
              },
            },
            customItems: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  id: { type: Type.STRING },
                  statement: { type: Type.STRING },
                  section: { type: Type.STRING },
                  label: { type: Type.STRING },
                  sign: { type: Type.STRING },
                  yearValues: {
                    type: Type.ARRAY,
                    items: {
                      type: Type.OBJECT,
                      properties: {
                        year: { type: Type.INTEGER },
                        value: { type: Type.NUMBER },
                      },
                      required: ['year', 'value'],
                    },
                  },
                },
                required: ['statement', 'section', 'label', 'sign', 'yearValues'],
              },
            },
            warnings: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
            },
          },
          required: ['detectedMetadata', 'years', 'customItems', 'warnings'],
        };

        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: EXCEL_PARSE_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Parse the uploaded Excel financial statements workbook "${fileName}" and extract every exact year, statement line item, unmapped custom item, and entity metadata without altering or inventing numbers.\n\nWORKBOOK SHEETS:\n${workbookText}`,
                config,
              }),
              EXCEL_PARSE_ATTEMPT_TIMEOUT_MS,
              model
            );

            const rawJson = (response.text ?? '{}').trim();
            const parsed = JSON.parse(rawJson) as {
              detectedMetadata?: Record<string, unknown>;
              years?: Array<Record<string, unknown>>;
              customItems?: Array<{
                id?: string;
                statement?: string;
                section?: string;
                label?: string;
                sign?: string;
                yearValues?: Array<{ year?: number; value?: number }>;
              }>;
              warnings?: unknown[];
            };

            if (!Array.isArray(parsed.years) || parsed.years.length === 0) {
              throw new Error('Incomplete AI response: no financial years were extracted from the uploaded workbook.');
            }

            const normalizedCustomItems = (Array.isArray(parsed.customItems) ? parsed.customItems : [])
              .filter(ci => ci && typeof ci.label === 'string' && ci.label.trim().length > 0)
              .map((ci, idx) => {
                const valuesByYear: Record<number, number> = {};
                if (Array.isArray(ci.yearValues)) {
                  ci.yearValues.forEach(yv => {
                    const yr = Math.trunc(Number(yv?.year));
                    const val = Number(yv?.value);
                    if (Number.isInteger(yr) && yr >= 1980 && yr <= 2100 && Number.isFinite(val)) {
                      valuesByYear[yr] = val;
                    }
                  });
                }
                const slug = (ci.label || `item_${idx}`)
                  .toLowerCase()
                  .replace(/[^a-z0-9]+/g, '_')
                  .replace(/^_+|_+$/g, '')
                  .slice(0, 32);
                return {
                  id: `custom_excel_${slug || idx}_${idx}`,
                  statement: (['income', 'balanceSheet', 'cashFlow', 'equity', 'fixedAssets'].includes(String(ci.statement))
                    ? ci.statement
                    : 'balanceSheet') as 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets',
                  section: typeof ci.section === 'string' && ci.section.trim() ? ci.section.trim() : 'General',
                  label: String(ci.label).trim(),
                  sign: ci.sign === 'negative' ? 'negative' : 'positive',
                  valuesByYear,
                };
              });

            const normalizedYears = parsed.years
              .map(y => ({
                year: Math.trunc(Number(y?.year)),
                classification: y?.classification === 'projected' ? 'projected' : 'previous',
                columnHeaderRaw: typeof y?.columnHeaderRaw === 'string' ? y.columnHeaderRaw : undefined,
                income: (y?.income && typeof y.income === 'object' ? y.income : {}) as Record<string, number>,
                previousOpexBreakdown:
                  y?.previousOpexBreakdown && typeof y.previousOpexBreakdown === 'object'
                    ? (y.previousOpexBreakdown as Record<string, number>)
                    : undefined,
                balanceSheet: (y?.balanceSheet && typeof y.balanceSheet === 'object' ? y.balanceSheet : {}) as Record<string, number>,
                cashFlow: (y?.cashFlow && typeof y.cashFlow === 'object' ? y.cashFlow : {}) as Record<string, number>,
                equity: (y?.equity && typeof y.equity === 'object' ? y.equity : {}) as Record<string, number>,
                fixedAssets: (y?.fixedAssets && typeof y.fixedAssets === 'object' ? y.fixedAssets : {}) as Record<string, number>,
              }))
              .filter(y => Number.isInteger(y.year) && y.year >= 1980 && y.year <= 2100)
              .sort((a, b) => a.year - b.year);

            if (normalizedYears.length === 0) {
              throw new Error('Incomplete AI response: no valid 4-digit financial years found in uploaded workbook.');
            }

            return {
              sourceFileName: fileName,
              uploadedAt: new Date().toISOString(),
              sheetNames: sanitizedSheets.map(s => s.sheetName),
              detectedMetadata: parsed.detectedMetadata || {},
              years: normalizedYears,
              customItems: normalizedCustomItems,
              warnings: Array.isArray(parsed.warnings)
                ? parsed.warnings.filter((w): w is string => typeof w === 'string')
                : [],
            };
          },
        });

        const payload: Record<string, unknown> = {
          ...resilient.value,
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
        };
        setCachedEntry(excelParseCache, cacheKey, payload);
        return payload;
      })().finally(() => {
        excelParseInFlight.delete(cacheKey);
      });
      excelParseInFlight.set(cacheKey, pending);
    }

    const result = await pending;
    return jsonResponse(result);
  } catch (err) {
    return handleError(err);
  }
}

async function handleGenerateReports(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets before generating AI financial statements from your uploaded workbook.',
          retryable: false,
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return jsonResponse({ error: 'Invalid request payload for AI financial statement generation.', retryable: false }, 400);
    }

    const entitySetup = (body.entitySetup && typeof body.entitySetup === 'object' ? body.entitySetup : {}) as Record<string, unknown>;
    const periodSelection = (body.periodSelection && typeof body.periodSelection === 'object' ? body.periodSelection : {}) as Record<string, unknown>;
    const years = Array.isArray(body.years) ? body.years : [];
    const customItems = Array.isArray(body.customItems) ? body.customItems : [];

    if (years.length === 0) {
      return jsonResponse(
        {
          error: 'At least one uploaded financial year must be included before generating reports.',
          retryable: false,
        },
        400
      );
    }

    const compactPayload = JSON.stringify({
      entitySetup: {
        companyName: entitySetup.companyName,
        entityType: entitySetup.entityType,
        accountingFramework: entitySetup.accountingFramework,
        reportingCurrency: entitySetup.reportingCurrency,
        reportingUnit: entitySetup.reportingUnit,
        financialYearEnd: entitySetup.financialYearEnd,
        auditorName: entitySetup.auditorName,
      },
      periodSelection: {
        periodSyncMode: periodSelection.periodSyncMode,
        selectedPreviousYears: periodSelection.selectedPreviousYears,
        selectedProjectedYears: periodSelection.selectedProjectedYears,
      },
      years: years.map((y: unknown) => {
        const obj = (y && typeof y === 'object' ? y : {}) as Record<string, unknown>;
        return {
          year: obj.year,
          classification: obj.classification,
          hasPrevOpexBreakdown: Boolean(
            obj.previousOpexBreakdown && Object.keys(obj.previousOpexBreakdown as Record<string, unknown>).length > 0
          ),
          income: obj.income,
          balanceSheet: obj.balanceSheet,
          cashFlow: obj.cashFlow,
          equity: obj.equity,
          fixedAssets: obj.fixedAssets,
        };
      }),
      customItems: customItems.slice(0, 60).map((ci: unknown) => {
        const c = (ci && typeof ci === 'object' ? ci : {}) as Record<string, unknown>;
        return {
          id: c.id,
          statement: c.statement,
          section: c.section,
          label: c.label,
          sign: c.sign,
        };
      }),
    });

    const cacheKey = await hashPayload(compactPayload);
    const cached = getCachedEntry(excelReportGenCache, cacheKey);
    if (cached) {
      return jsonResponse({
        ...cached,
        generatedAt: new Date().toISOString(),
      });
    }

    let pending = excelReportGenInFlight.get(cacheKey);
    if (!pending) {
      pending = (async (): Promise<Record<string, unknown>> => {
        const ai = getGeminiClient(apiKey);
        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            executiveSummary: { type: Type.STRING },
            recommendedFormatMode: { type: Type.STRING },
            reconciliationFindings: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
            },
            noteNarratives: {
              type: Type.OBJECT,
              properties: {
                note1CorporateInfo: { type: Type.STRING },
                note2BasisOfPreparation: { type: Type.STRING },
              },
              required: ['note1CorporateInfo', 'note2BasisOfPreparation'],
            },
            customItemSectionOverrides: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  id: { type: Type.STRING },
                  statement: { type: Type.STRING },
                  section: { type: Type.STRING },
                },
                required: ['id', 'statement', 'section'],
              },
            },
          },
          required: ['executiveSummary', 'recommendedFormatMode', 'reconciliationFindings', 'noteNarratives'],
        };

        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: EXCEL_GENERATE_REPORTS_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Verify the uploaded Excel financial statements against Entity Setup and Period Selection, verify Balance Sheet / Cash Flow checks on the exact verbatim numbers, and generate statutory Note 1 & Note 2 narratives.\n\nINPUT:\n${compactPayload}`,
                config,
              }),
              EXCEL_REPORT_GEN_TIMEOUT_MS,
              model
            );

            const rawText = (response.text ?? '{}').trim();
            const parsed = JSON.parse(rawText) as {
              executiveSummary?: unknown;
              recommendedFormatMode?: unknown;
              reconciliationFindings?: unknown;
              noteNarratives?: Record<string, unknown>;
              customItemSectionOverrides?: Array<Record<string, unknown>>;
            };

            if (typeof parsed.executiveSummary !== 'string' || !parsed.executiveSummary.trim()) {
              throw new Error('Incomplete AI response: missing executiveSummary for report generation.');
            }

            const recFmt =
              parsed.recommendedFormatMode === 'previous_format' || parsed.recommendedFormatMode === 'previous'
                ? 'previous_format'
                : parsed.recommendedFormatMode === 'projected_format' || parsed.recommendedFormatMode === 'projected'
                ? 'projected_format'
                : 'section76';

            const rawNotes =
              parsed.noteNarratives && typeof parsed.noteNarratives === 'object' ? parsed.noteNarratives : {};

            return {
              executiveSummary: parsed.executiveSummary.trim(),
              recommendedFormatMode: recFmt,
              reconciliationFindings: Array.isArray(parsed.reconciliationFindings)
                ? parsed.reconciliationFindings.filter((f): f is string => typeof f === 'string' && f.trim().length > 0)
                : [],
              noteNarratives: {
                note1CorporateInfo:
                  typeof rawNotes.note1CorporateInfo === 'string' && rawNotes.note1CorporateInfo.trim()
                    ? rawNotes.note1CorporateInfo.trim()
                    : undefined,
                note2BasisOfPreparation:
                  typeof rawNotes.note2BasisOfPreparation === 'string' && rawNotes.note2BasisOfPreparation.trim()
                    ? rawNotes.note2BasisOfPreparation.trim()
                    : undefined,
              },
              customItemSectionOverrides: Array.isArray(parsed.customItemSectionOverrides)
                ? parsed.customItemSectionOverrides
                    .filter(
                      o =>
                        o &&
                        typeof o.id === 'string' &&
                        typeof o.statement === 'string' &&
                        typeof o.section === 'string'
                    )
                    .map(o => ({
                      id: String(o.id),
                      statement: (['income', 'balanceSheet', 'cashFlow', 'equity', 'fixedAssets'].includes(
                        String(o.statement)
                      )
                        ? String(o.statement)
                        : 'balanceSheet') as 'income' | 'balanceSheet' | 'cashFlow' | 'equity' | 'fixedAssets',
                      section: String(o.section).trim(),
                    }))
                : [],
            };
          },
        });

        const payload: Record<string, unknown> = {
          ...resilient.value,
          generatedAt: new Date().toISOString(),
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
        };
        setCachedEntry(excelReportGenCache, cacheKey, payload);
        return payload;
      })().finally(() => {
        excelReportGenInFlight.delete(cacheKey);
      });
      excelReportGenInFlight.set(cacheKey, pending);
    }

    const result = await pending;
    return jsonResponse(result);
  } catch (err) {
    return handleError(err);
  }
}

async function handleReconciliationAnalyze(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets before running AI Automatic Statement Reconciliation.',
          retryable: false,
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return jsonResponse({ error: 'Invalid request payload for AI reconciliation.', retryable: false }, 400);
    }

    const discrepancies = Array.isArray(body.discrepancies) ? body.discrepancies : [];
    const yearSummaries = Array.isArray(body.yearSummaries) ? body.yearSummaries : [];
    const protectedInputs = Array.isArray(body.protectedInputs) ? body.protectedInputs : [];
    const hiddenConfigItems = Array.isArray(body.hiddenConfigItems) ? body.hiddenConfigItems : [];
    const customItems = Array.isArray(body.customItems) ? body.customItems : [];
    const recentChanges = Array.isArray(body.recentChanges) ? body.recentChanges : [];
    const companyProfile =
      body.companyProfile && typeof body.companyProfile === 'object' ? body.companyProfile : {};
    const assumptions =
      body.assumptions && typeof body.assumptions === 'object' ? body.assumptions : {};

    if (yearSummaries.length === 0) {
      return jsonResponse({ error: 'yearSummaries are required for AI reconciliation.', retryable: false }, 400);
    }

    if (discrepancies.length === 0) {
      return jsonResponse({
        analyzedAt: new Date().toISOString(),
        modelUsed: PRIMARY_GEMINI_MODEL,
        fallbackUsed: false,
        summary: 'All financial statements, cash flows, fixed assets, and equity schedules are fully reconciled with zero discrepancies.',
        proposals: [],
        unresolvedIssues: [],
      });
    }

    const compactInput = JSON.stringify({
      companyProfile,
      assumptions,
      discrepancies: discrepancies.slice(0, 40),
      protectedInputs: protectedInputs.slice(0, 120),
      hiddenConfigItems: hiddenConfigItems.slice(0, 60),
      customItems: customItems.slice(0, 40),
      recentChanges: recentChanges.slice(0, 10),
      yearSummaries: yearSummaries.slice(0, 25),
    });

    const cacheKey = await hashPayload(compactInput);
    const cached = getCachedEntry(reconciliationCache, cacheKey);
    if (cached) {
      return jsonResponse({
        ...cached,
        analyzedAt: new Date().toISOString(),
      });
    }

    const protectedKeySet = new Set<string>();
    const protectedLabelByKey = new Map<string, string>();
    const scheduleLockedYears = new Set<number>();
    for (const ys of yearSummaries) {
      if (ys && typeof ys === 'object') {
        const obj = ys as Record<string, unknown>;
        if (obj.isScheduleLocked && typeof obj.year === 'number') {
          scheduleLockedYears.add(obj.year);
        }
      }
    }
    for (const pi of protectedInputs) {
      if (pi && typeof pi === 'object') {
        const entry = pi as Record<string, unknown>;
        if (entry.isProtected !== false && typeof entry.key === 'string') {
          protectedKeySet.add(entry.key);
          protectedLabelByKey.set(entry.key, String(entry.label || entry.key));
        }
      }
    }

    let pending = reconciliationInFlight.get(cacheKey);
    if (!pending) {
      pending = (async (): Promise<Record<string, unknown>> => {
        const ai = getGeminiClient(apiKey);
        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            summary: { type: Type.STRING },
            proposals: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.INTEGER },
                  targetType: { type: Type.STRING },
                  statement: { type: Type.STRING },
                  field: { type: Type.STRING },
                  itemLabel: { type: Type.STRING },
                  originalValue: { type: Type.NUMBER },
                  proposedValue: { type: Type.NUMBER },
                  reason: { type: Type.STRING },
                  affectedItems: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                  calculationExplanation: { type: Type.STRING },
                  overallImpact: { type: Type.STRING },
                  modifiesProtectedUserInput: { type: Type.BOOLEAN },
                  permissionRequiredReason: { type: Type.STRING },
                },
                required: [
                  'year',
                  'targetType',
                  'statement',
                  'field',
                  'itemLabel',
                  'originalValue',
                  'proposedValue',
                  'reason',
                  'affectedItems',
                  'calculationExplanation',
                  'overallImpact',
                  'modifiesProtectedUserInput',
                ],
              },
            },
            unresolvedIssues: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.INTEGER },
                  title: { type: Type.STRING },
                  cause: { type: Type.STRING },
                  blockedByProtectedInputs: {
                    type: Type.ARRAY,
                    items: { type: Type.STRING },
                  },
                  recommendedAction: { type: Type.STRING },
                },
                required: ['title', 'cause', 'blockedByProtectedInputs', 'recommendedAction'],
              },
            },
          },
          required: ['summary', 'proposals', 'unresolvedIssues'],
        };

        const resilient = await executeResilientGeminiTask({
          models: RECONCILIATION_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: RECONCILIATION_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Analyze all detected discrepancies and propose realistic, accounting-sound adjustments to reconcile the financial statements while strictly respecting protectedInputs.\n\nMODEL DATA:\n${compactInput}`,
                config,
              }),
              RECONCILIATION_ATTEMPT_TIMEOUT_MS,
              model
            );

            const rawText = (response.text ?? '{}').trim();
            const parsed = JSON.parse(rawText) as {
              summary?: unknown;
              proposals?: unknown;
              unresolvedIssues?: unknown;
            };

            if (typeof parsed.summary !== 'string' || !parsed.summary.trim()) {
              throw new Error('Incomplete AI response: missing reconciliation summary.');
            }

            const validTargetTypes = new Set([
              'year_driver',
              'statement_cell',
              'fixed_asset_cell',
              'custom_item',
              'clear_cell_override',
            ]);
            const validStatements = new Set([
              'income',
              'balanceSheet',
              'cashFlow',
              'equity',
              'fixedAssets',
              'driver',
            ]);

            const rawProposals = Array.isArray(parsed.proposals) ? parsed.proposals : [];
            const seenTarget = new Set<string>();
            const normalizedProposals = rawProposals
              .filter(p => p && typeof p === 'object')
              .map((p, idx) => {
                const obj = p as Record<string, unknown>;
                const yr = Number(obj.year);
                const rawTargetType = String(obj.targetType || 'statement_cell');
                const targetType = validTargetTypes.has(rawTargetType) ? rawTargetType : 'statement_cell';
                const rawStmt = String(obj.statement || 'balanceSheet');
                const statement = validStatements.has(rawStmt) ? rawStmt : 'balanceSheet';
                const field = String(obj.field || '').trim();
                const origVal = Number.isFinite(Number(obj.originalValue)) ? Number(obj.originalValue) : 0;
                const propVal = Number.isFinite(Number(obj.proposedValue)) ? Number(obj.proposedValue) : origVal;
                const r2 = (n: number) => Math.round((n + Number.EPSILON) * 100) / 100;

                const stmtShort =
                  statement === 'balanceSheet'
                    ? 'bs'
                    : statement === 'cashFlow'
                    ? 'cf'
                    : statement === 'equity'
                    ? 'eq'
                    : statement;
                const targetKey =
                  targetType === 'year_driver'
                    ? `driver:${yr}:${field}`
                    : targetType === 'fixed_asset_cell'
                    ? `fa:${yr}:${field.replace(/^fa_/, '')}`
                    : targetType === 'custom_item'
                    ? `custom:${field}:${yr}`
                    : `cell:${stmtShort}_${field}:${yr}`;

                const isScheduleLockedField =
                  scheduleLockedYears.has(yr) &&
                  (field === 'financeCost' ||
                    field === 'adjFinanceCost' ||
                    field === 'financeCostPaid' ||
                    field === 'repaymentOfBorrowings' ||
                    field === 'financingRepaymentBorrowings' ||
                    field === 'longTermBorrowings');

                const matchesProtected =
                  protectedKeySet.has(targetKey) ||
                  protectedKeySet.has(`driver:${yr}:${field}`) ||
                  protectedKeySet.has(`cell:${stmtShort}_${field}:${yr}`) ||
                  isScheduleLockedField;

                const modifiesProtectedUserInput = Boolean(obj.modifiesProtectedUserInput) || matchesProtected;
                const rawPermReason = typeof obj.permissionRequiredReason === 'string' ? obj.permissionRequiredReason.trim() : '';
                const permissionRequiredReason = modifiesProtectedUserInput
                  ? rawPermReason ||
                    `This line item (${protectedLabelByKey.get(targetKey) || obj.itemLabel || field}) is a protected user-entered or schedule-locked input and requires your explicit permission before modification.`
                  : undefined;

                return {
                  id: `ai_prop_${yr}_${statement}_${field}_${idx}`,
                  year: yr,
                  targetType,
                  statement,
                  field,
                  itemLabel: String(obj.itemLabel || field),
                  targetKey,
                  originalValue: r2(origVal),
                  proposedValue: r2(propVal),
                  adjustmentAmount: r2(propVal - origVal),
                  reason: String(obj.reason || '').trim(),
                  affectedItems: Array.isArray(obj.affectedItems)
                    ? obj.affectedItems.filter((a): a is string => typeof a === 'string' && a.trim().length > 0)
                    : [],
                  calculationExplanation: String(obj.calculationExplanation || '').trim(),
                  overallImpact: String(obj.overallImpact || '').trim(),
                  modifiesProtectedUserInput,
                  permissionRequiredReason,
                  status: 'pending',
                };
              })
              .filter(p => {
                if (!Number.isInteger(p.year) || !p.field) return false;
                const dedupKey = `${p.year}|${p.statement}|${p.field}|${p.targetType}`;
                if (seenTarget.has(dedupKey)) return false;
                seenTarget.add(dedupKey);
                return true;
              });

            const rawUnresolved = Array.isArray(parsed.unresolvedIssues) ? parsed.unresolvedIssues : [];
            const normalizedUnresolved = rawUnresolved
              .filter(u => u && typeof u === 'object')
              .map((u, idx) => {
                const obj = u as Record<string, unknown>;
                return {
                  id: `ai_unres_${idx}`,
                  year: Number.isInteger(Number(obj.year)) ? Number(obj.year) : undefined,
                  title: String(obj.title || 'Unresolved Discrepancy'),
                  cause: String(obj.cause || ''),
                  blockedByProtectedInputs: Array.isArray(obj.blockedByProtectedInputs)
                    ? obj.blockedByProtectedInputs.filter((s): s is string => typeof s === 'string')
                    : [],
                  recommendedAction: String(obj.recommendedAction || ''),
                };
              });

            return {
              summary: parsed.summary.trim(),
              proposals: normalizedProposals,
              unresolvedIssues: normalizedUnresolved,
            };
          },
        });

        const payload: Record<string, unknown> = {
          ...resilient.value,
          analyzedAt: new Date().toISOString(),
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
        };
        setCachedEntry(reconciliationCache, cacheKey, payload);
        return payload;
      })().finally(() => {
        reconciliationInFlight.delete(cacheKey);
      });
      reconciliationInFlight.set(cacheKey, pending);
    }

    const result = await pending;
    return jsonResponse(result);
  } catch (err) {
    return handleError(err);
  }
}

async function handleProjectedLoanRepaymentRecommend(request: Request, env: Env): Promise<Response> {
  try {
    const apiKey = getApiKey(env);
    if (!apiKey) {
      return jsonResponse(
        {
          error: 'GEMINI_API_KEY is not configured. Add it in Cloudflare Workers & Pages > Settings > Variables and Secrets to enable AI-assisted loan repayment schedule recommendations.',
          retryable: false,
        },
        503
      );
    }

    const parsedBody = await readJsonBody(request);
    if (!parsedBody.ok) return parsedBody.response;
    const body = parsedBody.data as Record<string, unknown> | undefined;
    if (!body || typeof body !== 'object') {
      return jsonResponse({ error: 'Invalid request body for projected loan repayment recommendation.', retryable: false }, 400);
    }

    const openingLongTermLoan = Math.max(0, Number(body.openingLongTermLoan) || 0);
    const applicableInterestRatePct = Math.max(0, Number(body.applicableInterestRatePct) || 0);
    const openingCash = Number(body.openingCash) || 0;
    const rawYears = Array.isArray(body.projectedYears) ? body.projectedYears : [];
    if (rawYears.length === 0) {
      return jsonResponse({ error: 'At least one projected year is required.', retryable: false }, 400);
    }

    const r2 = (n: number): number => Math.round((n + Number.EPSILON) * 100) / 100;
    const sanitizedYears = rawYears
      .filter((y): y is Record<string, unknown> => Boolean(y && typeof y === 'object'))
      .map(y => ({
        year: Math.trunc(Number(y.year)),
        projectedRevenue: r2(Number(y.projectedRevenue) || 0),
        projectedEbitda: r2(Number(y.projectedEbitda) || 0),
        preFinancingOcf: r2(Number(y.preFinancingOcf) || 0),
        projectedCapex: Math.max(0, r2(Number(y.projectedCapex) || 0)),
        projectedDividends: Math.max(0, r2(Number(y.projectedDividends) || 0)),
        authorizedAdditions: Math.max(0, r2(Number(y.authorizedAdditions) || 0)),
        capitalizedInterest: Math.max(0, r2(Number(y.capitalizedInterest) || 0)),
        shortTermBorrowings: Math.max(0, r2(Number(y.shortTermBorrowings) || 0)),
        isScheduleLocked: Boolean(y.isScheduleLocked),
        isUserProtected: Boolean(y.isUserProtected),
        lockedClosingLt: y.lockedClosingLt !== undefined ? Math.max(0, r2(Number(y.lockedClosingLt) || 0)) : undefined,
        currentLtRepayment: Math.max(0, r2(Number(y.currentLtRepayment) || 0)),
      }))
      .filter(y => Number.isInteger(y.year) && y.year >= 1980 && y.year <= 2150)
      .sort((a, b) => a.year - b.year);

    if (sanitizedYears.length === 0) {
      return jsonResponse({ error: 'No valid projected years were provided.', retryable: false }, 400);
    }

    const companyProfile = body.companyProfile && typeof body.companyProfile === 'object' ? body.companyProfile : {};
    const assumptions = body.assumptions && typeof body.assumptions === 'object' ? body.assumptions : {};

    const compactInput = JSON.stringify({
      companyProfile,
      assumptions,
      openingLongTermLoan,
      applicableInterestRatePct,
      openingCash,
      finalProjectedYearMustBeZero: sanitizedYears[sanitizedYears.length - 1].year,
      projectedYears: sanitizedYears,
    });

    const cacheKey = await hashPayload(compactInput);
    const cached = getCachedEntry(projLoanRecommendCache, cacheKey);
    if (cached) {
      return jsonResponse({
        ...cached,
        generatedAt: new Date().toISOString(),
      });
    }

    let pending = projLoanRecommendInFlight.get(cacheKey);
    if (!pending) {
      pending = (async (): Promise<Record<string, unknown>> => {
        const ai = getGeminiClient(apiKey);
        const responseSchema = {
          type: Type.OBJECT,
          properties: {
            methodologySummary: { type: Type.STRING },
            years: {
              type: Type.ARRAY,
              items: {
                type: Type.OBJECT,
                properties: {
                  year: { type: Type.INTEGER },
                  recommendedLtRepayment: { type: Type.NUMBER },
                  rationale: { type: Type.STRING },
                },
                required: ['year', 'recommendedLtRepayment', 'rationale'],
              },
            },
          },
          required: ['methodologySummary', 'years'],
        };

        const resilient = await executeResilientGeminiTask({
          models: AI_FALLBACK_CHAIN,
          maxRetriesPerModel: 2,
          invoke: async (model, stripThinking) => {
            const config: Record<string, unknown> = {
              systemInstruction: PROJECTED_LOAN_REPAY_SYSTEM_INSTRUCTION,
              responseMimeType: 'application/json',
              responseSchema,
            };
            if (!stripThinking) {
              config.thinkingConfig = { thinkingLevel: ThinkingLevel.LOW };
            }

            const response = await withTimeout(
              ai.models.generateContent({
                model,
                contents: `Recommend a realistic, cash-capacity-aligned annual Long-Term Loan repayment schedule across projected years [${sanitizedYears.map(y => y.year).join(',')}] reducing opening balance ${openingLongTermLoan} smoothly to 0.00 in FY ${sanitizedYears[sanitizedYears.length - 1].year}.\n\nINPUT:\n${compactInput}`,
                config,
              }),
              LOAN_ATTEMPT_TIMEOUT_MS,
              model
            );

            const rawText = (response.text ?? '{}').trim();
            const parsed = JSON.parse(rawText) as {
              methodologySummary?: unknown;
              years?: Array<{
                year?: unknown;
                recommendedLtRepayment?: unknown;
                rationale?: unknown;
              }>;
            };

            if (typeof parsed.methodologySummary !== 'string' || !parsed.methodologySummary.trim()) {
              throw new Error('Incomplete AI response: missing methodologySummary.');
            }
            if (!Array.isArray(parsed.years) || parsed.years.length === 0) {
              throw new Error('Incomplete AI response: missing projected years repayment recommendations.');
            }

            const aiByYear = new Map<number, { repay: number; rationale: string }>();
            for (const item of parsed.years) {
              if (!item || typeof item !== 'object') continue;
              const yr = Math.trunc(Number(item.year));
              const rep = Number(item.recommendedLtRepayment);
              if (Number.isInteger(yr) && Number.isFinite(rep)) {
                aiByYear.set(yr, {
                  repay: Math.max(0, r2(rep)),
                  rationale: typeof item.rationale === 'string' ? item.rationale.trim() : '',
                });
              }
            }

            const verifiedYears: Array<{
              year: number;
              openingLongTermLoan: number;
              authorizedAdditionalBorrowings: number;
              recommendedLtRepayment: number;
              closingLongTermLoan: number;
              rationale: string;
            }> = [];

            let runningLT = openingLongTermLoan;
            const lastUnprotectedIdx = sanitizedYears.reduce(
              (acc, y, i) => (!y.isScheduleLocked && !y.isUserProtected ? i : acc),
              -1
            );

            for (let i = 0; i < sanitizedYears.length; i++) {
              const y = sanitizedYears[i];
              const avail = Math.max(0, r2(runningLT + y.authorizedAdditions + y.capitalizedInterest));
              const aiRec = aiByYear.get(y.year);

              let repay = 0;
              let closing = 0;
              let rationale = aiRec?.rationale || 'Capacity-aligned gradual amortization.';

              if (y.isScheduleLocked || y.isUserProtected) {
                if (y.lockedClosingLt !== undefined) {
                  closing = Math.min(avail, Math.max(0, y.lockedClosingLt));
                  repay = Math.max(0, r2(avail - closing));
                } else {
                  repay = Math.min(avail, y.currentLtRepayment);
                  closing = Math.max(0, r2(avail - repay));
                }
                rationale = y.isScheduleLocked
                  ? 'Preserved locked Repayment Schedule obligation.'
                  : 'Preserved protected user-entered loan figure.';
              } else if (i === lastUnprotectedIdx) {
                repay = avail;
                closing = 0;
                rationale = aiRec?.rationale || `Final terminal settlement reducing Long-Term Loan to 0.00 (NIL) in FY ${y.year}.`;
              } else {
                const candidate = aiRec ? aiRec.repay : Math.round(avail / Math.max(1, sanitizedYears.length - i));
                repay = Math.min(avail, Math.max(0, r2(candidate)));
                closing = Math.max(0, r2(avail - repay));
              }

              verifiedYears.push({
                year: y.year,
                openingLongTermLoan: runningLT,
                authorizedAdditionalBorrowings: y.authorizedAdditions,
                recommendedLtRepayment: repay,
                closingLongTermLoan: closing,
                rationale,
              });
              runningLT = closing;
            }

            const finalRow = verifiedYears[verifiedYears.length - 1];
            return {
              methodologySummary: parsed.methodologySummary.trim(),
              isFinalProjectedYearNil: finalRow ? Math.abs(finalRow.closingLongTermLoan) < 0.05 : true,
              deterministicVerified: true,
              years: verifiedYears,
            };
          },
        });

        const payload: Record<string, unknown> = {
          ...resilient.value,
          generatedAt: new Date().toISOString(),
          modelUsed: resilient.modelUsed,
          fallbackUsed: resilient.fallbackUsed,
        };
        setCachedEntry(projLoanRecommendCache, cacheKey, payload);
        return payload;
      })().finally(() => {
        projLoanRecommendInFlight.delete(cacheKey);
      });
      projLoanRecommendInFlight.set(cacheKey, pending);
    }

    const result = await pending;
    return jsonResponse(result);
  } catch (err) {
    return handleError(err);
  }
}

export default {
  async fetch(request: Request, env: Env, _ctx: ExecutionContext): Promise<Response> {
    const url = new URL(request.url);
    const { pathname } = url;
    const method = request.method.toUpperCase();

    if (pathname.startsWith('/api/')) {
      if (pathname === '/api/health') {
        if (method !== 'GET' && method !== 'HEAD') {
          return jsonResponse({ error: 'Method not allowed.' }, 405);
        }
        return jsonResponse({
          ok: true,
          runtime: 'cloudflare-worker',
          aiConfigured: Boolean(getApiKey(env)),
        });
      }

      if (pathname === '/api/repayment-schedule/parse') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleRepaymentScheduleParse(request, env);
      }

      if (pathname === '/api/repayment-schedule/analyze-period-wise') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleAnalyzePeriodWise(request, env);
      }

      if (pathname === '/api/loan-adjustment/calculate') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleLoanAdjustmentCalculate(request, env, url);
      }

      if (pathname === '/api/financial-statements/parse-excel') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleParseExcel(request, env);
      }

      if (pathname === '/api/financial-statements/generate-reports') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleGenerateReports(request, env);
      }

      if (pathname === '/api/reconciliation/analyze') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleReconciliationAnalyze(request, env);
      }

      if (pathname === '/api/projected-loan-repayment/recommend') {
        if (method !== 'POST') return jsonResponse({ error: 'Method not allowed.' }, 405);
        return handleProjectedLoanRepaymentRecommend(request, env);
      }

      return jsonResponse({ error: `API endpoint not found: ${pathname}` }, 404);
    }

    // Serve all static assets and SPA routes from the existing Vite build output (./dist)
    return env.ASSETS.fetch(request);
  },
};
