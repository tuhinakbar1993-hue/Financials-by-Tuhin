import 'dotenv/config';
import express from 'express';
import { createHash } from 'node:crypto';
import { createServer as createHttpServer } from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createServer as createViteServer } from 'vite';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import {
  computeDeterministicLoanAdjustmentYears,
  reconcileAndValidateAIPlanYears,
} from './src/services/deterministicLoanAdjustment';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PRIMARY_GEMINI_MODEL = 'gemini-4-hydrogen';
const BACKUP_GEMINI_MODEL = 'gemini-3.1-flash-lite';
const AI_FALLBACK_CHAIN: readonly string[] = [PRIMARY_GEMINI_MODEL, BACKUP_GEMINI_MODEL];
const CACHE_TTL_MS = 30 * 60 * 1000;
const MAX_CACHE_ENTRIES = 64;
const LOAN_ATTEMPT_TIMEOUT_MS = 18_000;
const OCR_ATTEMPT_TIMEOUT_MS = 28_000;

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

function hashPayload(input: string): string {
  return createHash('sha256').update(input).digest('hex');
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
      userMessage: `Gemini API authentication failed (${rawMsg}). Check GEMINI_API_KEY in Settings > Secrets.`,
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
        // Handle model-specific thinkingConfig rejection gracefully without wasting retries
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
          // Skip extra retries on 404 model unavailable; fall back to next model immediately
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

interface InFlightTask<T> {
  promise: Promise<T>;
  listeners: Set<(evt: { phase: string; message: string; model?: string; attempt?: number }) => void>;
}

async function startServer() {
  const app = express();
  const httpServer = createHttpServer(app);
  const port = Number(process.env.PORT || 3000);
  const ocrParseCache = new Map<string, CacheEntry<Record<string, unknown>>>();
  const loanAdjustmentCache = new Map<string, CacheEntry<Record<string, unknown>>>();
  const ocrInFlight = new Map<string, InFlightTask<Record<string, unknown>>>();
  const loanAdjInFlight = new Map<string, InFlightTask<Record<string, unknown>>>();

  app.use(express.json({ limit: '25mb' }));

  // Health check
  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  // Server-side Multimodal Scanned PDF / Image Repayment Schedule Extraction Fallback
  app.post('/api/repayment-schedule/parse', async (req, res) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        return res.status(503).json({
          error: 'GEMINI_API_KEY is not configured for OCR fallback on scanned PDFs/images. Use text-based PDF, Excel (.xlsx/.xls), CSV, or Paste Table fallback.',
        });
      }

      const { fileName, mimeType, base64Data } = req.body as {
        fileName?: string;
        mimeType?: string;
        base64Data?: string;
      };

      if (!base64Data || !mimeType) {
        return res.status(400).json({ error: 'Missing uploaded file content (base64Data / mimeType).' });
      }

      const ocrCacheKey = hashPayload(`${mimeType}|${base64Data}`);
      const cachedOcr = getCachedEntry(ocrParseCache, ocrCacheKey);
      if (cachedOcr) {
        return res.json(cachedOcr);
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
      return res.json(parsed);
    } catch (err) {
      if (err instanceof AIExhaustedError) {
        return res.status(err.status).json({
          error: err.message,
          retryable: err.retryable,
          attemptsCount: err.attemptsCount,
          modelsTried: err.modelsTried,
        });
      }
      const classified = classifyGeminiError(err);
      return res.status(classified.status).json({ error: classified.userMessage, retryable: classified.retryable });
    }
  });

  // Server-side AI-Based Loan Adjustment Engine (Deterministic IFRS 9 Math + Multi-Model AI Retry/Fallback + Optional SSE Progress Stream)
  app.post('/api/loan-adjustment/calculate', async (req, res) => {
    const wantsStream =
      req.query.stream === '1' ||
      (typeof req.headers.accept === 'string' && req.headers.accept.includes('text/event-stream'));

    const sendJsonOrStreamError = (status: number, bodyObj: Record<string, unknown>) => {
      if (wantsStream) {
        if (!res.headersSent) {
          res.setHeader('Content-Type', 'text/event-stream');
          res.setHeader('Cache-Control', 'no-cache');
          res.setHeader('Connection', 'keep-alive');
          res.flushHeaders?.();
        }
        res.write(`data: ${JSON.stringify({ type: 'error', status, ...bodyObj })}\n\n`);
        res.end();
        return;
      }
      return res.status(status).json(bodyObj);
    };

    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        return sendJsonOrStreamError(503, {
          error:
            'GEMINI_API_KEY is not configured. Open Settings > Secrets to configure your Gemini API key before running AI-Based Loan Adjustment.',
          retryable: false,
        });
      }

      const body = req.body as Record<string, unknown> | undefined;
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

      if (wantsStream) {
        res.setHeader('Content-Type', 'text/event-stream');
        res.setHeader('Cache-Control', 'no-cache');
        res.setHeader('Connection', 'keep-alive');
        res.flushHeaders?.();
      }

      const emitStatus = (evt: { phase: string; message: string; model?: string; attempt?: number }) => {
        if (wantsStream && !res.writableEnded) {
          res.write(`data: ${JSON.stringify({ type: 'status', ...evt })}\n\n`);
        }
      };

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
      const adjCacheKey = hashPayload(canonicalCacheInput);
      const cachedAdj = getCachedEntry(loanAdjustmentCache, adjCacheKey);
      if (cachedAdj) {
        const freshResult = {
          ...cachedAdj,
          generatedAt: new Date().toISOString(),
        };
        if (wantsStream) {
          emitStatus({ phase: 'cache_hit', message: 'Loaded verified loan adjustment from fast cache...' });
          res.write(`data: ${JSON.stringify({ type: 'result', data: freshResult })}\n\n`);
          res.end();
          return;
        }
        return res.json(freshResult);
      }

      let task = loanAdjInFlight.get(adjCacheKey);
      if (!task) {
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

        task = { promise: runPromise, listeners };
        loanAdjInFlight.set(adjCacheKey, task);
      }

      if (wantsStream) {
        task.listeners.add(emitStatus);
      }

      try {
        const resultPayload = await task.promise;
        if (wantsStream) {
          if (!res.writableEnded) {
            res.write(`data: ${JSON.stringify({ type: 'result', data: resultPayload })}\n\n`);
            res.end();
          }
          return;
        }
        return res.json(resultPayload);
      } finally {
        if (wantsStream) {
          task.listeners.delete(emitStatus);
        }
      }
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
  });

  const isProd = process.env.NODE_ENV === 'production';
  if (!isProd) {
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: false,
        ws: { server: httpServer },
      },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  httpServer.listen(port, '0.0.0.0', () => {
    console.log(`Financials with Tuhin server listening on http://0.0.0.0:${port}`);
  });
}

startServer().catch(err => {
  console.error('Server startup failed:', err);
  process.exit(1);
});
