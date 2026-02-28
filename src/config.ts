import { InvocationContext } from "@azure/functions";
import schema from "./references/schema.json";
import template from "./references/template.json";
import { Config } from "./models/Config";
import { ExternalConnectors } from "@microsoft/microsoft-graph-types";

// Developer-provided unique ID
// Must be between 3 and 32 characters in length
// Must only contain alphanumeric characters
// Cannot begin with Microsoft or some disallowed id values
// https://learn.microsoft.com/en-us/graph/api/resources/externalconnectors-externalconnection?view=graph-rest-1.0#properties
const disallowedConnectorIds = [
  "Microsoft",
  "None",
  "Directory",
  "Exchange",
  "ExchangeArchive",
  "LinkedIn",
  "Mailbox",
  "OneDriveBusiness",
  "SharePoint",
  "Teams",
  "Yammer",
  "Connectors",
  "TaskFabric",
  "PowerBI",
  "Assistant",
  "TopicEngine",
  "MSFT_All_Connectors",
];

// [Customization point]
// If you need additional logic to initialize configuration or validation, you can add them here
/**
 * Builds the configuration object based on environment variables.
 */
export function initConfig(context: InvocationContext): Config {
  const config = {
    context: context,
    clientId: process.env.AZURE_CLIENT_ID,
    connector: {
      id: `${process.env.CONNECTOR_ID}`,
      name: process.env.CONNECTOR_NAME,
      fmpApiKey: process.env.FMP_API_KEY,
      aclGroupId: process.env.CONNECTOR_ACL_GROUP_ID,
      description: process.env.CONNECTOR_DESCRIPTION,
      schema: schema as ExternalConnectors.Schema,
      template: template,
      symbols: process.env.CONNECTOR_SYMBOLS,
    },
  };
  validateConfig(config);
  context.log("Configuration object initialized");

  return config;
}

// [Customization point]
// If you need additional validation logic, you can add it here
/**
 * Validates the configuration object.
 * @param {Config} config - The configuration object to validate.
 */
export function validateConfig(config: Config): void {
  if (!config.clientId) {
    throw new Error("Invalid configuration: Missing clientId");
  }
  if (!config.connector.id) {
    throw new Error("Invalid configuration: Missing connector id");
  }
  if (!config.connector.name) {
    throw new Error("Invalid configuration: Missing connector name");
  }
  if (!config.connector.description) {
    throw new Error("Invalid configuration: Missing connector description");
  }
  if (!config.connector.schema) {
    throw new Error("Invalid configuration: Missing connector schema");
  }
  if (!config.connector.template) {
    throw new Error("Invalid configuration: Missing connector template");
  }
  if (!config.connector.fmpApiKey) {
    throw new Error("Invalid configuration: Missing FMP_API_KEY");
  }
  if (!config.connector.aclGroupId) {
    throw new Error("Invalid configuration: Missing CONNECTOR_ACL_GROUP_ID");
  }
  if (!config.connector.symbols) {
    throw new Error("Invalid configuration: Missing CONNECTOR_SYMBOLS");
  }
  const symbolList = config.connector.symbols.split(",").map((s) => s.trim()).filter(Boolean);
  if (!symbolList.length) {
    throw new Error("Invalid configuration: No stock symbols found in CONNECTOR_SYMBOLS");
  }
  if (symbolList.length > 5) {
    throw new Error("Invalid configuration: CONNECTOR_SYMBOLS must contain at most 5 symbols");
  }
  validateConnectorId(config.connector.id);
}

/**
 * Validates the connector ID.
 * @param {string} id - The connector ID to validate.
 * @throws {Error} If the connector ID is invalid.
 */
export function validateConnectorId(id: string): void {
  if (!id) throw new Error("Connector ID is required.");
  if (id.length < 3 || id.length > 32) {
    throw new Error("Connector ID must be between 3 and 32 characters long.");
  }
  if (!/^[a-zA-Z0-9]+$/.test(id)) {
    throw new Error("Connector ID must contain only alphanumeric characters.");
  }
  if (disallowedConnectorIds.some((item) => id.toLowerCase().startsWith(item.toLowerCase()))) {
    throw new Error(`Connector ID cannot start with: ${disallowedConnectorIds.join(", ")}.`);
  }
}
