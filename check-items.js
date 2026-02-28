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
  const symbols = ['AAPL', 'MSFT', 'GOOGL', 'AMZN', 'TSLA'];

  console.log('=== CHECKING INDIVIDUAL ITEMS ===');
  let found = 0;
  for (const symbol of symbols) {
    const res = await fetch(`https://graph.microsoft.com/v1.0/external/connections/FMPFinancialData/items/fmp${symbol}`, { headers });
    let data;
    try { data = await res.json(); } catch(e) { console.log(`${symbol}: parse error ${res.status}`); continue; }
    if (data.error) {
      console.log(`${symbol}: NOT FOUND (${data.error.code})`);
    } else {
      found++;
      const p = data.properties || {};
      console.log(`${symbol}: FOUND`);
      console.log(`   Company: ${p.companyName}`);
      console.log(`   Price: $${p.price}`);
      console.log(`   Change: ${p.change} (${p.changePercent?.toFixed ? p.changePercent.toFixed(2) : p.changePercent}%)`);
      console.log(`   Market Cap: $${p.marketCap?.toLocaleString?.() ?? p.marketCap}`);
      console.log(`   Last Updated: ${p.lastUpdated}`);
      console.log(`   ACL entries: ${data.acl?.length ?? 'n/a'}`);
    }
  }
  console.log(`\nSummary: ${found}/${symbols.length} items found in connector`);

  // Also check search via Microsoft Search
  console.log('\n=== MICROSOFT SEARCH TEST ===');
  const searchBody = JSON.stringify({
    requests: [{
      entityTypes: ['externalItem'],
      contentSources: ['/external/connections/FMPFinancialData'],
      query: { queryString: 'stock' },
      fields: ['id', 'symbol', 'companyName', 'price', 'lastUpdated']
    }]
  });
  let searchRes, searchData;
  try {
    searchRes = await fetch('https://graph.microsoft.com/v1.0/search/query', {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: searchBody
    });
    searchData = await searchRes.json();
  } catch(e) {
    console.log('Search parse error:', e.message);
    return;
  }
  if (searchData.error) {
    console.log('Search error:', searchData.error.code, searchData.error.message);
  } else {
    const hits = searchData.value?.[0]?.hitsContainers?.[0]?.hits ?? [];
    console.log('Search hits: ' + hits.length);
    hits.slice(0, 3).forEach(h => {
      console.log('  - ' + h.resource?.id + ': ' + h.resource?.properties?.companyName);
    });
  }
}

main().catch(e => console.error('Error:', e.message));
