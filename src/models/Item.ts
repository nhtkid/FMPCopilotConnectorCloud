// [Customization point]
// If you need additional properties in the item object, you can add them here
/**
 * Represents a stock item fetched from the Financial Modeling Prep (FMP) API.
 * This is an internal representation of the item before it is translated
 * into a Graph API item for further ingestion to the Graph API.
 */
export interface Item {
  id: string;
  symbol: string;
  companyName: string;
  exchange: string;
  searchSymbolMatches: string;
  searchNameMatches: string;
  sector: string;
  industry: string;
  price: number;
  change: number;
  changePercent: number;
  marketCap: number;
  ceo: string;
  website: string;
  description: string;
  lastUpdated: string;
  priceHistory: string; // JSON string: last 5 days of OHLCV data
  reportPeriod: string;
  reportDate: string;
  revenue: number;
  grossProfit: number;
  operatingIncome: number;
  netIncome: number;
  totalAssets: number;
  totalLiabilities: number;
  totalEquity: number;
  operatingCashFlow: number;
  investingCashFlow: number;
  financingCashFlow: number;
  freeCashFlow: number;
}
