# High-Level Architecture

This document outlines the data flow and high-level architecture of the FMP Copilot Connector. The architecture is designed to be simple and follows a top-down data flow from the external data source to the end user.

## Data Flow Diagram

```mermaid
graph TD
    %% Compact styling for 9:16 screens
    classDef source fill:#e1f5fe,stroke:#3182ce,stroke-width:2px
    classDef compute fill:#fff3e0,stroke:#0288d1,stroke-width:2px
    classDef connector fill:#e8f5e9,stroke:#388e3c,stroke-width:2px
    classDef graph fill:#f3e5f5,stroke:#7b1fa2,stroke-width:2px
    classDef copilot fill:#fce4ec,stroke:#8e24aa,stroke-width:2px

    A["🌐 External Data<br/>FMP Financial APIs"]:::source
    B["⚡ Azure Function App<br/>M365 Agent Toolkit"]:::compute
    C["🔐 Copilot Connector<br/>ACL control"]:::connector
    D["📊 Microsoft Graph"]:::graph
    E["🤖 M365 Copilot"]:::copilot

    A -->|Fetch data| B
    B -->|Transform & ACL| C
    C -->|Index| D
    D -->|Search| E
```

## Components

1. **External Data (FMP Financial APIs)**: The source of truth for raw financial data (stock prices, company profiles, income statements, etc.).
2. **Azure Function App**: The ingestion engine built using the **M365 Agent Toolkit**. It is responsible for crawling the external APIs, transforming the data into the required schema, and attaching Access Control Lists (ACLs).
3. **Copilot Connector with ACL control**: Acts as the bridge to Microsoft 365, ensuring that only authorized users can access specific financial records based on the applied ACLs.
4. **Microsoft Graph**: The central data repository where the external financial data is indexed and stored securely alongside other M365 data.
5. **M365 Copilot**: The end-user interface where users can query financial insights using natural language, retrieving grounded and permission-trimmed results.
