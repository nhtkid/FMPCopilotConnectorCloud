import { delay } from "./utils";
import { getClient } from "./graphClient";
import { Config } from "./models/Config";

const retryInterval = 15_000; // 15 seconds
const client = getClient();

export class SchemaMismatchError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "SchemaMismatchError";
  }
}

/**
 * Creates a schema for the connection in Microsoft Graph.
 * @param config - The configuration object.
 * @param id - The ID of the connection.
 * @param schema - The schema to create.
 */
async function createSchema(config: Config) {
  try {
    config.context.log(
      `Creating schema for connection ${config.connector.id}. This should take under 10 minutes...`
    );

    await client
      .api(`/external/connections/${config.connector.id}/schema`)
      .header("content-type", "application/json")
      .post({
        baseType: "microsoft.graph.externalItem",
        properties: config.connector.schema,
      });

    config.context.log(`Schema for connection ${config.connector.id} was created`);
  } catch (e) {
    config.context.error(e);
  }
}

/**
 * Retrieves the schema for the connection from Microsoft Graph.
 * @param config - The configuration object.
 */
async function getSchema(config: Config): Promise<any> {
  return await client.api(`/external/connections/${config.connector.id}/schema`).get();
}

function normalizeType(value: string | undefined): string {
  return (value ?? "").toLowerCase();
}

function getSchemaTypeMap(properties: any[] | undefined): Map<string, string> {
  const map = new Map<string, string>();
  for (const property of properties ?? []) {
    if (property?.name) {
      map.set(property.name, normalizeType(property.type));
    }
  }
  return map;
}

function getTypeDiffSummary(expected: Map<string, string>, actual: Map<string, string>): string[] {
  const diffs: string[] = [];

  for (const [name, expectedType] of expected.entries()) {
    const actualType = actual.get(name);
    if (!actualType) {
      diffs.push(`${name}: missing in deployed schema (expected ${expectedType})`);
      continue;
    }
    if (expectedType !== actualType) {
      diffs.push(`${name}: expected ${expectedType}, deployed ${actualType}`);
    }
  }

  return diffs;
}

/**
 * Checks if the schema for the connection exists.
 * @param config - The configuration object.
 * @returns True if the schema exists, false otherwise.
 */
export async function schemaExists(config: Config): Promise<any> {
  try {
    await getSchema(config);
    return true;
  } catch (e) {
    config.context.error(`Can't find the schema for connection ${config.connector.id}: ${e}`);
    return false;
  }
}

/**
 * Ensures that the schema exists in Microsoft Graph.
 * @param config - The configuration object.
 */
export async function ensureSchema(config: Config): Promise<void> {
  try {
    const deployedSchema = await getSchema(config);
    const expectedTypes = getSchemaTypeMap(config.connector.schema as any[]);
    const actualTypes = getSchemaTypeMap(deployedSchema?.properties);
    const differences = getTypeDiffSummary(expectedTypes, actualTypes);

    if (differences.length > 0) {
      throw new SchemaMismatchError(
        `Schema mismatch detected for connection ${config.connector.id}: ${differences.join("; ")}`
      );
    }
  } catch (e) {
    if (e instanceof SchemaMismatchError) {
      throw e;
    }

    if (e.statusCode === 404) {
      // If the schema does not exist, create it
      await createSchema(config);
    } else {
      // If the error is not 404, retry
      await delay(retryInterval);
      await ensureSchema(config);
    }
  }
}
