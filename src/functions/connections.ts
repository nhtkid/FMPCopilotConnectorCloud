import { app, HttpRequest, HttpResponseInit, InvocationContext, Timer } from "@azure/functions";
import {
  clearConnectionItems,
  deleteConnection,
  ensureConnection,
  isConnectionReady,
  setSearchSettings,
} from "../connection";
import { ensureSchema } from "../schema";
import { SchemaMismatchError } from "../schema";
import { ingestContent } from "../ingest";
import { initConfig } from "../config";
import { getLastCrawl, saveLastCrawl } from "../services/crawlService";

let fullCrawlInProgress = false;
let retractInProgress = false;
let deployConnectionInProgress = false;

/**
 * The deployConnection function is responsible for ensuring the connection, schema, and search settings are in place.
 * It also starts the ingestion of the content.
 * @param {Timer} timer - The timer object
 * @param {InvocationContext} context - The context object of the current invocation
 * @returns {Promise<void>}
 */
export async function deployConnection(timer: Timer, context: InvocationContext): Promise<void> {
  if (deployConnectionInProgress) {
    context.warn("Deploy connection already in progress...");
    return;
  }

  deployConnectionInProgress = true;

  // Initializes the configuration for the current invocation
  const config = initConfig(context);
  const initialTimestamp = Date.now();
  try {
    // Creates the connection
    const connectionResult = await ensureConnection(config, initialTimestamp);
    if (connectionResult) {
      try {
        await ensureSchema(config);
      } catch (e) {
        const isDevelopment = process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development";
        if (!(e instanceof SchemaMismatchError) || !isDevelopment) {
          throw e;
        }

        context.warn(`${e.message}. Recreating connection in Development to apply schema changes.`);
        const deleted = await deleteConnection(config, Date.now());
        if (!deleted) {
          throw new Error(`Failed to delete connection ${config.connector.id} for schema reset.`);
        }

        const recreated = await ensureConnection(config, Date.now());
        if (!recreated) {
          throw new Error(`Failed to recreate connection ${config.connector.id} after schema reset.`);
        }

        await saveLastCrawl(new Date(0));
        await ensureSchema(config);
      }

      // Updates the search settings with the result template
      await setSearchSettings(config);

      // Starts a full crawl only once for initial bootstrap.
      // After the first successful crawl, rely on daily incremental crawls
      // to avoid unnecessary API usage.
      const lastCrawl = await getLastCrawl();
      const hasCompletedInitialFullCrawl = !!lastCrawl && lastCrawl.getTime() > 0;
      const isDevelopment = process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development";
      const shouldForceFullCrawlOnStartup = isDevelopment;

      if (shouldForceFullCrawlOnStartup) {
        context.log("Development startup detected. Running full crawl once for this F5 session.");
        await fullCrawl(timer, context);
      } else if (!hasCompletedInitialFullCrawl) {
        await fullCrawl(timer, context);
      } else {
        context.log("Initial full crawl already completed. Skipping startup full crawl.");
      }
    }
  } finally {
    deployConnectionInProgress = false;
  }
}

/**
 * The fullCrawl function is responsible for ingesting all the content from the source system
 * @param {Timer} timer - The timer object
 * @param {InvocationContext} context - The context object of the current invocation
 * @returns {Promise<void>}
 */
export async function fullCrawl(timer: Timer, context: InvocationContext): Promise<void> {
  // Initializes the configuration for the current invocation
  const config = initConfig(context);

  const connectionReady = await isConnectionReady(config);
  if (!connectionReady) {
    context.warn("Connection not ready yet...");
    return;
  }

  fullCrawlInProgress = true;
  const nextCrawl = new Date();

  context.log("Starting full crawl...");
  // Starts the full ingestion of the contents
  // Full crawl always ingests all configured items
  try {
    await ingestContent(config);
    await saveLastCrawl(nextCrawl);
    context.log("Finished full crawl...");
  } catch (e) {
    context.error(`Full crawl failed: ${e.message}`);
  } finally {
    fullCrawlInProgress = false;
  }
}

/**
 * The incrementalCrawl function is responsible for ingesting the content that has changed since the last sync
 * @param {Timer} timer - The timer object
 * @param {InvocationContext} context - The context object of the current invocation
 * @returns {Promise<void>}
 */
export async function incrementalCrawl(timer: Timer, context: InvocationContext): Promise<void> {
  // Initializes the configuration for the current invocation
  const config = initConfig(context);

  const connectionReady = await isConnectionReady(config);
  if (!connectionReady) {
    context.warn("Connection not ready yet...");
    return;
  }

  if (fullCrawlInProgress) {
    context.warn("Full crawl in progress, skipping incremental...");
    return;
  }

  if (deployConnectionInProgress) {
    context.warn("Deploy connection in progress, skipping incremental...");
    return;
  }

  if (retractInProgress) {
    context.warn("Retract in progress, skipping incremental...");
    return;
  }

  context.log("Starting incremental crawl...");
  const nextCrawl = new Date();
  const lastCrawl = await getLastCrawl();
  // Starts the delta ingestion of the contents

  try {
    await ingestContent(config, lastCrawl);
    await saveLastCrawl(nextCrawl);
    context.log("Finished incremental crawl...");
  } catch (e) {
    context.error(`Incremental crawl failed: ${e.message}`);
  }
}

/**
 * The deleteConnection function is responsible for ensuring the connection, schema, and search settings are in place.
 * It also starts the ingestion of the content.
 * @param {HttpRequest} request - The request object
 * @param {InvocationContext} context - The context object of the current invocation
 * @returns {Promise<void>}
 */
export async function retractConnection(
  request: HttpRequest,
  context: InvocationContext
): Promise<HttpResponseInit> {
  // Initializes the configuration for the current invocation
  const config = initConfig(context);

  const connectionReady = await isConnectionReady(config);
  if (!connectionReady) {
    context.warn("Connection not ready yet...");
    return;
  }

  fullCrawlInProgress = false;
  retractInProgress = false;

  // Deletes the connection
  const initialTimestamp = Date.now();
  await deleteConnection(config, initialTimestamp);
  await saveLastCrawl(new Date(0));

  retractInProgress = false;

  return null;
}

/**
 * The clearConnection function is responsible for clearing the connection items
 * @param {HttpRequest} request - The request object
 * @param {InvocationContext} context - The context object of the current invocation
 * @returns {Promise<void>}
 */
export async function clearConnection(
  request: HttpRequest,
  context: InvocationContext
): Promise<HttpResponseInit> {
  // Initializes the configuration for the current invocation
  const config = initConfig(context);

  const connectionReady = await isConnectionReady(config);
  if (!connectionReady) {
    context.warn("Connection not ready yet...");
    return;
  }

  if (fullCrawlInProgress) {
    context.warn("Full crawl in progress...");
    return;
  }

  await clearConnectionItems(config);
  await saveLastCrawl(new Date(0));

  return null;
}

const currentDate = new Date();
const cronExpression = `0 0 0 ${currentDate.getUTCDate()} ${currentDate.getUTCMonth() + 1} *`;
app.timer("deployConnection", {
  // Runs once a year to ensure connection exists
  schedule: cronExpression,
  // POC: full crawl is triggered manually via F5 (runOnStartup in Dev)
  runOnStartup: process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development",
  handler: deployConnection,
});

app.timer("fullCrawl", {
  // Full crawl is effectively disabled on a recurring schedule for this POC.
  // It only runs explicitly via the Development HTTP endpoint when needed.
  schedule: "0 0 0 1 1 *",
  runOnStartup: false,
  handler: fullCrawl,
});

app.timer("incrementalCrawl", {
  // POC: runs once daily at noon UTC for delta updates
  // NCRONTAB format: {second} {minute} {hour} {day} {month} {day-of-week}
  schedule: "0 0 12 * * *",
  runOnStartup: false,
  handler: incrementalCrawl,
});

if (process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development") {
  app.http("retract", {
    methods: ["POST"],
    authLevel: "anonymous",
    handler: retractConnection,
  });
}

if (process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development") {
  app.http("clear", {
    methods: ["POST"],
    authLevel: "anonymous",
    handler: clearConnection,
  });
}

// HTTP trigger to deploy connection + full crawl on-demand in Development
// This replaces the old runOnStartup: true which burned API calls on every restart
if (process.env.AZURE_FUNCTIONS_ENVIRONMENT === "Development") {
  app.http("deploy", {
    methods: ["POST"],
    authLevel: "anonymous",
    handler: async (request: HttpRequest, context: InvocationContext) => {
      await deployConnection(null as any, context);
      return { status: 200, body: "Deploy + full crawl completed" };
    },
  });

  app.http("crawl", {
    methods: ["POST"],
    authLevel: "anonymous",
    handler: async (request: HttpRequest, context: InvocationContext) => {
      await fullCrawl(null as any, context);
      return { status: 200, body: "Full crawl completed" };
    },
  });
}
