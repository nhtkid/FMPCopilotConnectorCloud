# Power Platform Custom Connector vs Copilot Connector (formerly “Graph connector”): choosing the right external knowledge path

When you want Microsoft 365 Copilot to use data that lives outside Microsoft 365, there are (at least) two common paths:

- **Power Platform Custom Connector**: great when Copilot/agents need to **call an API to perform an action** (create/update something, run a workflow, fetch a live value on demand). It’s “tool invocation” oriented.
- **Copilot connector (Microsoft Graph External Connectors)**: best when you want external data to become **discoverable knowledge** inside the Microsoft 365 ecosystem—**indexed**, **searchable**, and **permission-trimmed**—so Copilot can ground answers on it like any other enterprise content.

For this project, we wanted the second outcome: bring an external dataset into Microsoft 365 as external knowledge, then showcase different ways to consume it.

[SCREENSHOT PLACEHOLDER: a one-slide comparison table of “Custom Connector vs Copilot connector”]

---

## What we built

We created a **Copilot connector** using **Microsoft 365 Agents Toolkit (TeamsFx) in VS Code**, and deployed it as an **Azure Function App**. Our connector ingests data from **Financial Modeling Prep (FMP) APIs**, transforms it into **Microsoft Graph External Items**, attaches an **ACL**, and publishes it to an **External Connection**.

High-level flow (also captured in our repo diagram):

1. **Fetch** data from FMP APIs
2. **Transform** it into a Graph External Item shape (content + properties)
3. **Apply ACL** so only the intended audience can see results
4. **Ingest** into Microsoft Graph External Connectors
5. **Consume** it from Microsoft 365 Copilot experiences

[SCREENSHOT PLACEHOLDER: architecture diagram]

---

## How we implemented it (repo-backed)

### 1) Azure Functions as the ingestion engine

We used Azure Functions (Node.js, v4 programming model) as a scheduled ingestion service:

- A “connection deployment” function ensures the external connection exists and is correctly configured.
- A **full crawl** can re-ingest everything when needed.
- An **incremental crawl** refreshes only what changed.

In this repo those entry points live in:
- `src/functions/connections.ts` (timer triggers + dev-only HTTP triggers such as `/api/deploy`, `/api/crawl`, `/api/clear`, `/api/retract`)

Why Functions? It’s a clean fit for “crawl → transform → ingest” jobs, and M365 Agents Toolkit makes provisioning/deployment much smoother than hand-rolling Azure + Entra resources.

[SCREENSHOT PLACEHOLDER: Azure Portal → Function App → functions list]

### 2) External Connection, schema, and the search result experience

A Copilot connector is not just “dumping JSON.” Two design steps matter:

- **Schema**: decide what fields you want to query, filter, and display. We keep the schema definition in `src/references/schema.json` and deploy/validate it through `src/schema.ts`.
- **Result template**: decide how results appear in Microsoft Search / Copilot. We use an Adaptive Card template in `src/references/template.json` and apply it via `setSearchSettings` in `src/connection.ts`.

[SCREENSHOT PLACEHOLDER: M365 Admin Center → Search & intelligence → Connectors → connection details]
[SCREENSHOT PLACEHOLDER: Copilot Chat showing a connector result card]

### 3) Transforming source items into Graph External Items

We represent the source data internally, then map it to the Graph External Item contract:

- Transform: `src/custom/getExternalItemFromItem.ts`
- Ingest loop: `src/ingest.ts` (writes items with `PUT /external/connections/{id}/items/{itemId}`)

This is where we control:
- **Item IDs** (stable, deterministic)
- **Content** (what Copilot can ground on)
- **Properties** (metadata for the schema)

### 4) Permission trimming with ACLs

Indexing is only half the story—**security trimming** is the other half.

We attach an ACL to each external item so results only show up for authorized users. In our sample we used a **group-based grant**:

- ACL shaping: `src/custom/getAclFromItem.ts`
- Configured via `CONNECTOR_ACL_GROUP_ID`

This makes it practical to demo “the same query” yielding different results depending on who asks.

---

## Three ways we consumed the same external knowledge

We showcased three consumption paths (not all are represented in code, but they all used the same indexed external content):

1. **Copilot Chat**: end users ask questions and Copilot grounds responses with connector results (once the connector is enabled to appear in results in the tenant).
2. **Customized Agent (Declarative Agent)**: an agent experience that can explicitly use the connector-backed content source for grounded answers.
3. **Researcher**: a research-style workflow where grounding on indexed enterprise content becomes especially valuable.

The main takeaway: once you’ve indexed external knowledge via a Copilot connector, you can reuse it across multiple Copilot experiences without rebuilding the data plumbing.

---

## Issues we hit (and how we solved them)

### 1) Admin consent & permissions (401/403)

**Symptom:** connection creation / ingestion fails with 401/403 because the Graph app permissions haven’t received tenant-wide admin consent.

**Mitigation we implemented:**
- Clear “admin consent” guidance in the workflow.
- A retry loop so you can grant consent and let the run continue.
- A helper script: `scripts/admin-consent.js`

**Lesson:** treat consent as a first-class setup step in any connector project—especially when demoing to a fresh dev tenant.

### 2) Schema changes are not “just a redeploy”

**Symptom:** schema drift/mismatch when iterating on fields or display.

**Mitigation we implemented:**
- Schema deployment + validation in `src/schema.ts`
- A specific `SchemaMismatchError` path so developers see what changed

**Lesson:** finalize schema early, and build a predictable “schema evolution” workflow (in dev, sometimes recreating the connection is the quickest path).

### 3) Throttling / rate limits (429)

**Symptom:** source API throttling (429) during crawl.

**Mitigation we implemented:**
- Exponential backoff and retry in the FMP fetch helper (`src/custom/getAllItemsFromAPI.ts`)
- A simple daily API call budget guard
- Incremental logic that skips expensive follow-up calls if the latest quote hasn’t changed since the last crawl

**Lesson:** incremental design is both a cost and reliability feature, not just an optimization.

### 4) Incremental crawl state in the cloud

**Symptom:** tracking `lastCrawl` is easy locally, but can be fragile in cloud deployments (redeployments/scale-out can reset local filesystem state).

**What we did:** we kept state simple for the demo (`src/services/crawlService.ts` persists to `tmp/lastCrawl.json`).

**Lesson:** for production, move incremental state to durable storage (Blob/Table/Cosmos DB) so crawl behavior is consistent across instances.

---

## What we learned

- Choose **Custom Connector** when you need **actions/tools**; choose a **Copilot connector** when you need **searchable, reusable knowledge** inside M365.
- Treat **schema + result template** as product design, not plumbing.
- **ACLs** are essential: permission trimming is what makes external knowledge safe.
- Plan for real-world ops early: **admin consent**, **429 handling**, and **durable incremental state**.
- Once indexed, the same external knowledge can power multiple experiences: **Copilot Chat**, **Customized Agents**, and **Researcher**.

---

### References (Microsoft Learn)

- Copilot connectors overview: https://learn.microsoft.com/graph/connecting-external-content-connectors-overview
- Connectors API overview: https://learn.microsoft.com/graph/api/resources/connectors-api-overview?view=graph-rest-1.0
- Create/update external items (PUT items): https://learn.microsoft.com/graph/api/externalconnectors-externalconnection-put-items?view=graph-rest-1.0
- Manage items + ACL: https://learn.microsoft.com/graph/connecting-external-content-manage-items#access-control-list

[SCREENSHOT PLACEHOLDER: “Include connector results” toggle in M365 Admin Center]
