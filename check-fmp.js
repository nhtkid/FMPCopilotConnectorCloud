const msal = require('@azure/msal-node');

const FMP_API_KEY = process.env.FMP_API_KEY;
const FMP_BASE_URL = 'https://financialmodelingprep.com/stable';
const symbols = ['AAPL', 'MSFT', 'GOOGL', 'AMZN', 'TSLA'];

if (!FMP_API_KEY) {
  throw new Error('Missing required env var: FMP_API_KEY');
}

async function main() {
  console.log('=== FMP API CHECK ===');
  for (const symbol of symbols) {
    try {
      const quoteRes = await fetch(`${FMP_BASE_URL}/quote?symbol=${symbol}&apikey=${FMP_API_KEY}`);
      const profileRes = await fetch(`${FMP_BASE_URL}/profile?symbol=${symbol}&apikey=${FMP_API_KEY}`);
      const histRes = await fetch(`${FMP_BASE_URL}/historical-price-eod/full?symbol=${symbol}&apikey=${FMP_API_KEY}`);

      const quote = await quoteRes.json();
      const profile = await profileRes.json();
      const hist = await histRes.json();

      const q = Array.isArray(quote) ? quote[0] : quote;
      const p = Array.isArray(profile) ? profile[0] : profile;
      const histArr = Array.isArray(hist) ? hist : (hist?.historical ?? []);

      console.log(`\n${symbol}:`);
      console.log(`  Quote: status=${quoteRes.status}, price=${q?.price}, marketCap=${q?.marketCap}, timestamp=${q?.timestamp}`);
      console.log(`  Profile: status=${profileRes.status}, company=${p?.companyName}, mktCap=${p?.mktCap}`);
      console.log(`  History: status=${histRes.status}, entries=${histArr.length}`);

      // Check if marketCap fits Int32
      const mc = p?.mktCap ?? q?.marketCap ?? 0;
      if (mc > 2147483647) {
        console.log(`  ⚠️  marketCap ${mc} EXCEEDS Int32 max (2,147,483,647) — needs Int64 annotation`);
      }
    } catch(e) {
      console.log(`${symbol}: ERROR - ${e.message}`);
    }
  }
}

main().catch(e => console.error('Error:', e.message));
