import { ExternalConnectors } from "@microsoft/microsoft-graph-types";
import { getClient } from "./graphClient";
import { Config } from "./models/Config";
import { getAllItems } from "./services/itemsService";
import { getExternalItemFromItem } from "./custom/getExternalItemFromItem";
import { getFmpApiCallCount } from "./custom/getAllItemsFromAPI";
import { ResponseType } from "@microsoft/microsoft-graph-client";

const client = getClient();

/**
 * Loads the content into the Graph API.
 * @param config - The configuration object.
 * @param doc - The document to load.
 * @returns A promise that resolves when the content has been loaded.
 */
async function loadContent(config: Config, item: ExternalConnectors.ExternalItem): Promise<boolean> {
  const itemId = item.id;

  // Remove the ID from the item to avoid conflicts
  delete item.id;

  try {
    const url = `/external/connections/${config.connector.id}/items/${itemId}`;

    config.context.log(`PUT ${url}`);
    config.context.log(JSON.stringify(item, null, 4));

    const response = (await client
      .api(url)
      .responseType(ResponseType.RAW)
      .header("content-type", "application/json")
      .put(item)) as Response;

    if (response && "ok" in response && !response.ok) {
      throw new Error(`Graph PUT failed for ${itemId} with status ${response.status}`);
    }

    config.context.log(`Successfully loaded ${itemId}`);
    return true;
  } catch (e: any) {
    config.context.error(`Failed to load ${itemId}: ${e.message}`);
    config.context.error(`Error code: ${e.code ?? "N/A"}, statusCode: ${e.statusCode ?? "N/A"}`);
    if (e.body) {
      try {
        const body = typeof e.body === "string" ? e.body : JSON.stringify(e.body);
        const parsed = JSON.parse(body);
        config.context.error(`Graph error: ${parsed?.error?.message ?? parsed?.innerError?.message ?? body.slice(0, 500)}`);
      } catch (_) {
        const bodyStr = typeof e.body === "string" ? e.body : String(e.body);
        config.context.error(`Raw error body (first 500 chars): ${bodyStr.slice(0, 500)}`);
      }
    }
    if (e.headers) {
      const contentType = e.headers?.get?.("content-type") ?? e.headers?.["content-type"] ?? "unknown";
      config.context.error(`Response content-type: ${contentType}`);
    }
    return false;
  }
}

/**
 * Ensures that the content is ingested into the Graph API.
 * @param config - The configuration object.
 */
export async function ingestContent(config: Config, since?: Date): Promise<void> {
  const symbols = config.connector.symbols
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean)
    .slice(0, 5);

  config.context.log(
    `[Ingest] Starting ${since ? "incremental" : "full"} ingest for up to ${symbols.length} symbol(s)`
  );

  let processedItems = 0;
  let successfulLoads = 0;
  let failedLoads = 0;

  // Get all items from the API asynchronously using the generator function
  // this is a custom implementation to get items from the API
  for await (const item of getAllItems(config, since)) {
    processedItems++;
    config.context.log(`[Ingest ${processedItems}] Transforming ${item.id}`);

    const transformedItem = getExternalItemFromItem(item, config.connector.aclGroupId);

    // Copilot connector API, load content item by item
    // this is a custom implementation to load the content into the Graph API
    // you can customize this function to fit your needs
    // if you want to load the content in bulk, you can accumulate several items
    // and use the batch API
    // https://learn.microsoft.com/en-us/graph/json-batching?tabs=http
    config.context.log(`[Ingest ${processedItems}] Replicating ${item.id} to Graph`);
    const loaded = await loadContent(config, transformedItem);
    if (loaded) {
      successfulLoads++;
      config.context.log(`[Ingest ${processedItems}] Replicated ${item.id}`);
    } else {
      failedLoads++;
      config.context.warn(`[Ingest ${processedItems}] Failed to replicate ${item.id}`);
    }
  }

  config.context.log(
    `[Ingest] Completed: processed=${processedItems}, replicated=${successfulLoads}, failed=${failedLoads}`
  );

  config.context.log(`FMP API calls used today so far: ${getFmpApiCallCount()} / 240`);
}
