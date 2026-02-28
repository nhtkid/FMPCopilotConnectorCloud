import { Config } from "../models/Config";
import { Item } from "../models/Item";

const FMP_BASE_URL = "https://financialmodelingprep.com/stable";
const MAX_SYMBOLS = 5;
const PRICE_HISTORY_DAYS = 5;
const STATEMENT_PERIOD = "annual";
const STATEMENT_LIMIT = 1;
const MAX_FMP_RETRIES = 2;        // reduced from 4 — fewer retries = fewer wasted calls
const BASE_RETRY_DELAY_MS = 2_000;

// ── Daily API-call budget ──────────────────────────────────────────
// Free tier = 250 calls/day.  Reserve 10 for manual / diagnostic use.
const DAILY_BUDGET = 240;
let _apiCallCount = 0;
let _budgetDay = new Date().toISOString().slice(0, 10); // "YYYY-MM-DD"

type CrawlLogger = {
  log: (...args: any[]) => void;
};

/** Increment the counter; throws if the daily budget has been exhausted. */
function trackApiCall(): void {
  const today = new Date().toISOString().slice(0, 10);
  if (today !== _budgetDay) {
    // New day — reset the counter
    _budgetDay = today;
    _apiCallCount = 0;
  }
  _apiCallCount++;
  if (_apiCallCount > DAILY_BUDGET) {
    throw new Error(
      `FMP daily API budget exhausted (${DAILY_BUDGET} calls). ` +
      `Remaining calls preserved for tomorrow. ` +
      `Count today: ${_apiCallCount}`
    );
  }
}

/** Returns how many FMP API calls have been made today. */
export function getFmpApiCallCount(): number {
  return _apiCallCount;
}
// ────────────────────────────────────────────────────────────────────

function wait(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function asNumber(value: unknown): number {
  const num = Number(value);
  return Number.isFinite(num) ? num : 0;
}

function buildMatchesSummary(results: any[], maxEntries = 5): string {
  return (results ?? [])
    .slice(0, maxEntries)
    .map((entry) => {
      const symbol = entry?.symbol ?? "";
      const name = entry?.name ?? entry?.companyName ?? "";
      const exchange = entry?.exchange ?? entry?.exchangeShortName ?? "";
      return [symbol, name, exchange].filter(Boolean).join(" | ");
    })
    .filter(Boolean)
    .join(" ; ");
}

/**
 * Fetches data from the FMP API.
 * @param url - The full URL to fetch (including apikey query param).
 * @param label - A label used in error messages.
 * @returns A promise that resolves to the parsed JSON body.
 */
async function fetchFmp<T>(url: string, label: string, logger?: CrawlLogger): Promise<T> {
  let lastStatus: number | undefined;

  for (let attempt = 1; attempt <= MAX_FMP_RETRIES; attempt++) {
    logger?.log(`[FMP] ${label} request (attempt ${attempt}/${MAX_FMP_RETRIES})`);
    trackApiCall(); // count every actual HTTP request against the daily budget
    const response = await fetch(url);
    lastStatus = response.status;

    if (response.ok) {
      logger?.log(`[FMP] ${label} success (${response.status})`);
      return response.json() as Promise<T>;
    }

    const shouldRetry = response.status === 429 || response.status >= 500;
    if (!shouldRetry || attempt === MAX_FMP_RETRIES) {
      throw new Error(`FMP API error for ${label}: ${response.status} ${response.statusText}`);
    }

    const retryAfterHeader = response.headers.get("retry-after");
    const retryAfterSeconds = retryAfterHeader ? Number.parseInt(retryAfterHeader, 10) : NaN;
    const retryAfterMs = Number.isFinite(retryAfterSeconds) ? retryAfterSeconds * 1000 : 0;
    const exponentialBackoffMs = BASE_RETRY_DELAY_MS * 2 ** (attempt - 1);
    await wait(Math.max(retryAfterMs, exponentialBackoffMs));
  }

  throw new Error(`FMP API error for ${label}: ${lastStatus ?? "unknown status"}`);
}

// [Customization point]
// If you need additional logic to fetch data from the FMP API, you can add it here.
// FMP API docs: https://site.financialmodelingprep.com/developer/docs/quickstart
/**
 * Fetches up to MAX_SYMBOLS (5) stock items from FMP, each containing a real-time quote,
 * company profile, and the last PRICE_HISTORY_DAYS (5) days of end-of-day price history.
 *
 * The `since` parameter enables incremental crawls: if the quote timestamp is not newer
 * than `since`, the symbol is skipped to avoid redundant API calls.
 *
 * API calls per full crawl: 3 per symbol × 5 symbols = 15 calls
 * (well within the free-tier limit of 250 calls/day).
 *
 * @param config - The configuration object containing connector details.
 * @param since - Optional date for incremental crawl filtering.
 */
export async function* getAllItemsFromAPI(
  config: Config,
  since?: Date
): AsyncGenerator<Item> {
  const apiKey = config.connector.fmpApiKey;
  const symbols = config.connector.symbols
    .split(",")
    .map((s) => s.trim().toUpperCase())
    .filter(Boolean)
    .slice(0, MAX_SYMBOLS);

  config.context.log(
    `[Crawl] Starting ${since ? "incremental" : "full"} source crawl for ${symbols.length} symbol(s)`
  );

  for (const [index, symbol] of symbols.entries()) {
    const position = index + 1;
    config.context.log(`[Crawl ${position}/${symbols.length}] Symbol ${symbol}: starting`);

    // 1. Real-time quote
    const quotes = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/quote?symbol=${symbol}&apikey=${apiKey}`,
      `quote:${symbol}`,
      config.context
    );
    const quote = quotes?.[0];
    if (!quote) {
      config.context.log(`[Crawl ${position}/${symbols.length}] Symbol ${symbol}: no quote, skipped`);
      continue;
    }
    config.context.log(`[Crawl ${position}/${symbols.length}] Symbol ${symbol}: quote received`);

    // Incremental crawl: skip if the quote timestamp is not newer than the last crawl
    const lastUpdatedDate = quote.timestamp
      ? new Date(quote.timestamp * 1000)
      : new Date();
    if (since && lastUpdatedDate <= since) {
      config.context.log(
        `[Crawl ${position}/${symbols.length}] Symbol ${symbol}: unchanged since last crawl, skipped`
      );
      continue;
    }

    const encodedSymbol = encodeURIComponent(symbol);

    // 2. Company profile
    const profiles = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/profile?symbol=${encodedSymbol}&apikey=${apiKey}`,
      `profile:${symbol}`,
      config.context
    );
    const profile = profiles?.[0] ?? {};
    config.context.log(`[Crawl ${position}/${symbols.length}] Symbol ${symbol}: profile received`);

    // 3. Search Symbol
    const searchSymbolMatches = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/search-symbol?query=${encodedSymbol}&limit=5&apikey=${apiKey}`,
      `search-symbol:${symbol}`,
      config.context
    );
    config.context.log(
      `[Crawl ${position}/${symbols.length}] Symbol ${symbol}: search-symbol received (${searchSymbolMatches.length} match(es))`
    );

    const searchNameQuery = encodeURIComponent(profile.companyName ?? quote.name ?? symbol);
    const searchNameMatches = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/search-name?query=${searchNameQuery}&limit=5&apikey=${apiKey}`,
      `search-name:${symbol}`,
      config.context
    );
    config.context.log(
      `[Crawl ${position}/${symbols.length}] Symbol ${symbol}: search-name received (${searchNameMatches.length} match(es))`
    );

    // 4-6. Financial statements (latest annual record)
    const statementQuery = `symbol=${encodedSymbol}&period=${STATEMENT_PERIOD}&limit=${STATEMENT_LIMIT}&apikey=${apiKey}`;
    const incomeStatements = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/income-statement?${statementQuery}`,
      `income-statement:${symbol}`,
      config.context
    );
    const incomeStatement = incomeStatements?.[0] ?? {};

    const balanceSheets = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/balance-sheet-statement?${statementQuery}`,
      `balance-sheet-statement:${symbol}`,
      config.context
    );
    const balanceSheet = balanceSheets?.[0] ?? {};

    const cashFlowStatements = await fetchFmp<any[]>(
      `${FMP_BASE_URL}/cash-flow-statement?${statementQuery}`,
      `cash-flow-statement:${symbol}`,
      config.context
    );
    const cashFlowStatement = cashFlowStatements?.[0] ?? {};
    config.context.log(`[Crawl ${position}/${symbols.length}] Symbol ${symbol}: statements received`);

    // 7. Historical end-of-day prices (last PRICE_HISTORY_DAYS days, newest first)
    const historyData = await fetchFmp<any>(
      `${FMP_BASE_URL}/historical-price-eod/full?symbol=${encodedSymbol}&apikey=${apiKey}`,
      `history:${symbol}`,
      config.context
    );
    // FMP wraps the array in a `historical` property; fallback to direct array
    const history: any[] = Array.isArray(historyData)
      ? historyData.slice(0, PRICE_HISTORY_DAYS)
      : (historyData?.historical ?? []).slice(0, PRICE_HISTORY_DAYS);
    config.context.log(
      `[Crawl ${position}/${symbols.length}] Symbol ${symbol}: history received (${history.length} day(s))`
    );

    const historySummary = history
      .map((entry) => {
        const date = entry?.date ?? "n/a";
        const open = Number(entry?.open ?? 0).toFixed(2);
        const high = Number(entry?.high ?? 0).toFixed(2);
        const low = Number(entry?.low ?? 0).toFixed(2);
        const close = Number(entry?.close ?? 0).toFixed(2);
        return `${date}: O ${open}, H ${high}, L ${low}, C ${close}`;
      })
      .join(" | ");

    const item: Item = {
      id: `fmp${symbol}`,
      symbol,
      companyName: profile.companyName ?? quote.name ?? symbol,
      exchange: profile.exchangeShortName ?? quote.exchange ?? "",
      searchSymbolMatches: buildMatchesSummary(searchSymbolMatches),
      searchNameMatches: buildMatchesSummary(searchNameMatches),
      sector: profile.sector ?? "",
      industry: profile.industry ?? "",
      price: asNumber(quote.price),
      change: asNumber(quote.change),
      changePercent: asNumber(quote.changesPercentage),
      marketCap: asNumber(profile.mktCap ?? quote.marketCap),
      ceo: profile.ceo ?? "",
      website: profile.website ?? "",
      description: profile.description ?? "",
      lastUpdated: lastUpdatedDate.toISOString().slice(0, -5) + "Z",
      priceHistory: historySummary,
      reportPeriod: incomeStatement.period ?? balanceSheet.period ?? cashFlowStatement.period ?? "",
      reportDate:
        incomeStatement.date ??
        balanceSheet.date ??
        cashFlowStatement.date ??
        "",
      revenue: asNumber(incomeStatement.revenue),
      grossProfit: asNumber(incomeStatement.grossProfit),
      operatingIncome: asNumber(incomeStatement.operatingIncome),
      netIncome: asNumber(incomeStatement.netIncome),
      totalAssets: asNumber(balanceSheet.totalAssets),
      totalLiabilities: asNumber(balanceSheet.totalLiabilities),
      totalEquity: asNumber(balanceSheet.totalStockholdersEquity),
      operatingCashFlow: asNumber(cashFlowStatement.operatingCashFlow),
      investingCashFlow: asNumber(cashFlowStatement.netCashUsedForInvestingActivites),
      financingCashFlow: asNumber(cashFlowStatement.netCashUsedProvidedByFinancingActivities),
      freeCashFlow: asNumber(cashFlowStatement.freeCashFlow),
    };

    config.context.log(
      `[Crawl ${position}/${symbols.length}] Symbol ${symbol}: item prepared (${item.id})`
    );

    yield item;
  }

  config.context.log("[Crawl] Source crawl finished");
}
