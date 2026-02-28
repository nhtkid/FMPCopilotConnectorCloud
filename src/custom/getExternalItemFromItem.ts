import { Item } from "../models/Item";
import { ExternalConnectors } from "@microsoft/microsoft-graph-types";
import { getAclFromITem } from "./getAclFromItem";

const MAX_FIELD_LENGTH = 32_000;
const MAX_CONTENT_LENGTH = 8_000;

function formatFinancialMetric(value: number): string {
  if (!Number.isFinite(value)) {
    return "0";
  }
  return Math.trunc(value).toString();
}

function sanitizeText(value: string | undefined, maxLength = MAX_FIELD_LENGTH): string {
  if (!value) return "";

  return value
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, maxLength);
}

// [Customization point]
// If there is additional logic to transform the item, you can add it here
// This function is used to transform the item into a format that can be ingested by the Graph API.
// The item is transformed into an ExternalItem object that can be ingested by the Graph API.
// The ExternalItem object is used to represent the item in the Graph API.
// See the Graph API documentation to understand the structure of the ExternalItem object and how to convert the item into it.
// https://learn.microsoft.com/en-us/graph/api/resources/connectors-api-overview?view=graph-rest-1.0
// https://learn.microsoft.com/en-us/graph/api/externalconnectors-externalconnection-put-items?view=graph-rest-1.0

/**
 * @param item - The item to transform.
 * @returns
 */
export function getExternalItemFromItem(
  item: Item,
  aclGroupId: string
): ExternalConnectors.ExternalItem {
  const marketCap = Number.isFinite(item.marketCap) ? item.marketCap : 0;
  const companyName = sanitizeText(item.companyName);
  const symbol = sanitizeText(item.symbol);
  const exchange = sanitizeText(item.exchange);
  const searchSymbolMatches = sanitizeText(item.searchSymbolMatches);
  const searchNameMatches = sanitizeText(item.searchNameMatches);
  const sector = sanitizeText(item.sector);
  const industry = sanitizeText(item.industry);
  const ceo = sanitizeText(item.ceo);
  const website = sanitizeText(item.website);
  const priceHistory = sanitizeText(item.priceHistory);
  const reportPeriod = sanitizeText(item.reportPeriod);
  const reportDate = sanitizeText(item.reportDate);
  const description = sanitizeText(item.description, MAX_CONTENT_LENGTH);
  const marketCapValue = formatFinancialMetric(marketCap);
  const revenueValue = formatFinancialMetric(item.revenue);
  const grossProfitValue = formatFinancialMetric(item.grossProfit);
  const operatingIncomeValue = formatFinancialMetric(item.operatingIncome);
  const netIncomeValue = formatFinancialMetric(item.netIncome);
  const totalAssetsValue = formatFinancialMetric(item.totalAssets);
  const totalLiabilitiesValue = formatFinancialMetric(item.totalLiabilities);
  const totalEquityValue = formatFinancialMetric(item.totalEquity);
  const operatingCashFlowValue = formatFinancialMetric(item.operatingCashFlow);
  const investingCashFlowValue = formatFinancialMetric(item.investingCashFlow);
  const financingCashFlowValue = formatFinancialMetric(item.financingCashFlow);
  const freeCashFlowValue = formatFinancialMetric(item.freeCashFlow);

  return {
    id: item.id,
    properties: {
      "symbol@odata.type": "String",
      symbol,
      "companyName@odata.type": "String",
      companyName,
      "exchange@odata.type": "String",
      exchange,
      "searchSymbolMatches@odata.type": "String",
      searchSymbolMatches,
      "searchNameMatches@odata.type": "String",
      searchNameMatches,
      "sector@odata.type": "String",
      sector,
      "industry@odata.type": "String",
      industry,
      "price@odata.type": "Double",
      price: item.price,
      "change@odata.type": "Double",
      change: item.change,
      "changePercent@odata.type": "Double",
      changePercent: item.changePercent,
      "marketCap@odata.type": "String",
      marketCap: marketCapValue,
      "ceo@odata.type": "String",
      ceo,
      "website@odata.type": "String",
      website,
      "lastUpdated@odata.type": "DateTimeOffset",
      lastUpdated: item.lastUpdated,
      "priceHistory@odata.type": "String",
      priceHistory,
      "reportPeriod@odata.type": "String",
      reportPeriod,
      "reportDate@odata.type": "String",
      reportDate,
      "revenue@odata.type": "String",
      revenue: revenueValue,
      "grossProfit@odata.type": "String",
      grossProfit: grossProfitValue,
      "operatingIncome@odata.type": "String",
      operatingIncome: operatingIncomeValue,
      "netIncome@odata.type": "String",
      netIncome: netIncomeValue,
      "totalAssets@odata.type": "String",
      totalAssets: totalAssetsValue,
      "totalLiabilities@odata.type": "String",
      totalLiabilities: totalLiabilitiesValue,
      "totalEquity@odata.type": "String",
      totalEquity: totalEquityValue,
      "operatingCashFlow@odata.type": "String",
      operatingCashFlow: operatingCashFlowValue,
      "investingCashFlow@odata.type": "String",
      investingCashFlow: investingCashFlowValue,
      "financingCashFlow@odata.type": "String",
      financingCashFlow: financingCashFlowValue,
      "freeCashFlow@odata.type": "String",
      freeCashFlow: freeCashFlowValue,
    },
    content: {
      value: sanitizeText(
        `${companyName} (${symbol}) — ${description} Revenue: ${item.revenue}. Net income: ${item.netIncome}. Operating cash flow: ${item.operatingCashFlow}.`,
        MAX_CONTENT_LENGTH
      ),
      type: "text",
    },
    acl: getAclFromITem(item, aclGroupId),
  } as ExternalConnectors.ExternalItem;
}
