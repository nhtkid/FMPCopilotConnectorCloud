const msal = require('@azure/msal-node');

const clientId = process.env.AZURE_CLIENT_ID;
const clientSecret = process.env.AZURE_CLIENT_SECRET;
const tenantId = process.env.AZURE_TENANT_ID;

if (!clientId || !clientSecret || !tenantId) {
  throw new Error('Missing required env vars: AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID');
}

const msalApp = new msal.ConfidentialClientApplication({
  auth: {
    clientId,
    clientSecret,
    authority: 'https://login.microsoftonline.com/' + tenantId
  }
});

async function main() {
  const result = await msalApp.acquireTokenByClientCredential({ scopes: ['https://graph.microsoft.com/.default'] });
  const headers = { Authorization: 'Bearer ' + result.accessToken };

  // Delete the bad fmpAAPL item so it gets re-ingested cleanly
  const delRes = await fetch('https://graph.microsoft.com/v1.0/external/connections/FMPFinancialData/items/fmpAAPL', {
    method: 'DELETE',
    headers
  });
  console.log('DELETE fmpAAPL:', delRes.status, delRes.status === 204 ? 'OK (deleted)' : await delRes.text());
}

main().catch(e => console.error('Error:', e.message));
