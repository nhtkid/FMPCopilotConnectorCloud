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

  // Get raw AAPL response text
  const res = await fetch('https://graph.microsoft.com/v1.0/external/connections/FMPFinancialData/items/fmpAAPL', { headers });
  const rawText = await res.text();
  console.log('Status:', res.status);
  console.log('Raw response (first 1000 chars):');
  console.log(rawText.substring(0, 1000));
  console.log('...');
  console.log('Raw response (chars 190-220):');
  console.log(rawText.substring(190, 220));

  // Try to count items by checking each of AAPL
  // Also check the FMP API directly to see if it is returning data
  console.log('\n=== FMP API DIRECT CHECK ===');
  const fmpApiKey = process.env.FMP_API_KEY;
  if (!fmpApiKey) {
    throw new Error('Missing required env var: FMP_API_KEY');
  }
  const fmpRes = await fetch(`https://financialmodelingprep.com/stable/quote?symbol=AAPL&apikey=${fmpApiKey}`);
  const fmpText = await fmpRes.text();
  console.log('FMP API status:', fmpRes.status);
  console.log('FMP response (first 300 chars):', fmpText.substring(0, 300));
}

main().catch(e => console.error('Error:', e.message));
