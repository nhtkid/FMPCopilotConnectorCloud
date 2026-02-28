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

  console.log('Deleting connection FMPFinancialData...');
  const res = await fetch('https://graph.microsoft.com/v1.0/external/connections/FMPFinancialData', {
    method: 'DELETE',
    headers
  });
  const body = res.status === 204 ? '(no content)' : await res.text();
  console.log('DELETE status:', res.status, body.substring(0, 200));

  if (res.status === 204 || res.status === 200) {
    console.log('Connection deleted. Function host will recreate it with the new Double schema on next startup.');
  }
}

main().catch(e => console.error('Error:', e.message));
