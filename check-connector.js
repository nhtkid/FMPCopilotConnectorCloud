const msal = require('@azure/msal-node');

const clientId = process.env.AZURE_CLIENT_ID;
const clientSecret = process.env.AZURE_CLIENT_SECRET;
const tenantId = process.env.AZURE_TENANT_ID;
const connectorId = process.env.CONNECTOR_ID || 'FMPFinancialData';

if (!clientId || !clientSecret || !tenantId) {
  throw new Error('Missing required env vars: AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID');
}

const msalApp = new msal.ConfidentialClientApplication({
  auth: { clientId, clientSecret, authority: 'https://login.microsoftonline.com/' + tenantId }
});

async function main() {
  const result = await msalApp.acquireTokenByClientCredential({
    scopes: ['https://graph.microsoft.com/.default']
  });
  const token = result.accessToken;
  const headers = { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' };

  // 1. Check connection status
  const connRes = await fetch(`https://graph.microsoft.com/v1.0/external/connections/${connectorId}`, { headers });
  const conn = await connRes.json();
  console.log('\n=== CONNECTION STATUS ===');
  console.log(JSON.stringify({
    id: conn.id,
    name: conn.name,
    state: conn.state,
    description: conn.description,
    error: conn.error
  }, null, 2));

  if (conn.state !== 'ready') {
    console.log('\nConnection is not ready yet. No items to check.');
    return;
  }

  // 2. Check schema
  const schemaRes = await fetch(`https://graph.microsoft.com/v1.0/external/connections/${connectorId}/schema`, { headers });
  const schema = await schemaRes.json();
  console.log('\n=== SCHEMA ===');
  console.log('Properties count:', schema.properties?.length ?? 'N/A');
  console.log('Schema status:', schema.status ?? 'N/A');

  // 3. List a few items
  const itemsRes = await fetch(
    `https://graph.microsoft.com/v1.0/external/connections/${connectorId}/items?$top=10`,
    { headers }
  );
  const itemsData = await itemsRes.json();
  console.log('\n=== ITEMS ===');
  if (itemsData.error) {
    console.log('Error fetching items:', JSON.stringify(itemsData.error, null, 2));
  } else {
    const items = itemsData.value ?? [];
    console.log(`Items returned: ${items.length}`);
    items.forEach(item => {
      console.log(`  - ID: ${item.id}`);
      if (item.properties) {
        const p = item.properties;
        console.log(`    Symbol: ${p.symbol ?? p.tickerSymbol ?? 'n/a'}, Name: ${p.companyName ?? p.name ?? 'n/a'}, Price: ${p.price ?? p.lastPrice ?? 'n/a'}`);
      }
    });
    if (itemsData['@odata.nextLink']) {
      console.log('  (more items available via nextLink)');
    }
  }

  // 4. Check search settings / result template
  const settingsRes = await fetch(`https://graph.microsoft.com/v1.0/external/connections/${connectorId}?$select=searchSettings`, { headers });
  const settings = await settingsRes.json();
  const templates = settings.searchSettings?.searchResultTemplates ?? [];
  console.log('\n=== SEARCH SETTINGS ===');
  console.log(`Result templates configured: ${templates.length}`);
  templates.forEach(t => console.log(`  Template ID: ${t.id}, Priority: ${t.priority}`));
}

main().catch(e => {
  console.error('Error:', e.message);
  process.exit(1);
});
