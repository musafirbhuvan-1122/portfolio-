import express from 'express';
import cors from 'cors';
import axios from 'axios';
import * as cheerio from 'cheerio';
import multer from 'multer';
import * as xlsx from 'xlsx';

const app = express();
const port = 3000;

app.use(cors());
app.use(express.json());

const upload = multer({ storage: multer.memoryStorage() });

const USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36';

async function fetchFromScreener(ticker) {
  try {
    const url = `https://www.screener.in/company/${encodeURIComponent(ticker.toUpperCase())}/`;
    const response = await axios.get(url, {
      headers: { 'User-Agent': USER_AGENT },
      timeout: 10000
    });
    const $ = cheerio.load(response.data);
    
    let price = null;
    // Screener lists metrics inside list items with class 'flex' or similar
    $('li').each((i, el) => {
      const name = $(el).find('.name').text().trim();
      if (name.toLowerCase().includes('current price')) {
        const valText = $(el).find('.number').text().trim().replace(/,/g, '');
        if (valText) {
          price = parseFloat(valText);
        }
      }
    });

    if (price !== null && !isNaN(price)) {
      return { price, source: 'Screener' };
    }
    
    // Fallback search in page body text
    const priceMatch = response.data.match(/Current Price\s*.*?class="number">([\d,.]+)/i);
    if (priceMatch && priceMatch[1]) {
      return { price: parseFloat(priceMatch[1].replace(/,/g, '')), source: 'Screener' };
    }

    throw new Error('Price element not found on Screener page');
  } catch (err) {
    throw new Error(`Screener error: ${err.message}`);
  }
}

async function fetchFromTrendlyne(ticker) {
  try {
    // Trendlyne stock URLs are typically like https://trendlyne.com/equity/TCS/ or https://trendlyne.com/equity/1897/TCS/
    // We will search Trendlyne or try the direct ticker URL
    const url = `https://trendlyne.com/equity/${encodeURIComponent(ticker.toUpperCase())}/`;
    const response = await axios.get(url, {
      headers: { 'User-Agent': USER_AGENT },
      timeout: 10000
    });
    const $ = cheerio.load(response.data);
    
    // Trendlyne price element often has class "ltp" or similar inside a header or stock-price container
    let priceText = $('.ltp').first().text().trim();
    if (!priceText) {
      priceText = $('[class*="price"]').first().text().trim();
    }
    
    // Clean up text (remove currency symbols, spaces, commas)
    const cleaned = priceText.replace(/[^\d.]/g, '');
    if (cleaned) {
      const price = parseFloat(cleaned);
      if (!isNaN(price) && price > 0) {
        return { price, source: 'Trendlyne' };
      }
    }

    // Try finding via JSON-LD or meta tags
    const metaPrice = $('meta[property="og:price:amount"]').attr('content') || $('meta[name="twitter:data1"]').attr('content');
    if (metaPrice) {
      const price = parseFloat(metaPrice.replace(/[^\d.]/g, ''));
      if (!isNaN(price) && price > 0) {
        return { price, source: 'Trendlyne' };
      }
    }

    throw new Error('Price element not found on Trendlyne page');
  } catch (err) {
    throw new Error(`Trendlyne error: ${err.message}`);
  }
}

// Endpoint to fetch prices for multiple tickers
app.post('/api/update-prices', async (req, res) => {
  const { stocks } = req.body; // Array of { ticker }
  
  if (!stocks || !Array.isArray(stocks)) {
    return res.status(400).json({ error: 'stocks parameter must be an array' });
  }

  const results = [];
  
  for (const stock of stocks) {
    const ticker = stock.ticker.trim();
    if (!ticker) continue;

    let priceData = null;
    let errorMsg = null;

    // Try Screener first
    try {
      priceData = await fetchFromScreener(ticker);
    } catch (screenerErr) {
      // Fallback to Trendlyne
      try {
        priceData = await fetchFromTrendlyne(ticker);
      } catch (trendlyneErr) {
        errorMsg = `Could not fetch price from Screener or Trendlyne for "${ticker}".`;
      }
    }

    if (priceData) {
      results.push({
        ticker,
        currentPrice: priceData.price,
        source: priceData.source,
        success: true
      });
    } else {
      results.push({
        ticker,
        success: false,
        error: errorMsg
      });
    }
  }

  res.json({ results });
});

// Endpoint to generate a template
app.get('/api/template', (req, res) => {
  const wb = xlsx.utils.book_new();
  const wsData = [
    ['Ticker', 'Quantity', 'Buy Price'],
    ['RELIANCE', 10, 2450.50]
  ];
  const ws = xlsx.utils.aoa_to_sheet(wsData);
  xlsx.utils.book_append_sheet(wb, ws, 'Template');
  
  const buf = xlsx.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', 'attachment; filename=portfolio_template.xlsx');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// Endpoint to parse uploaded excel
app.post('/api/upload-template', upload.single('file'), (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded' });
  }

  try {
    const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data = xlsx.utils.sheet_to_json(worksheet, { header: 1 });

    if (data.length === 0) {
      return res.status(400).json({ error: 'Uploaded file is empty' });
    }

    const headers = data[0].map(h => (h ? h.toString().trim() : ''));
    const requiredHeaders = ['Ticker', 'Quantity', 'Buy Price'];
    
    // Check missing headers
    const missing = requiredHeaders.filter(rh => !headers.includes(rh));
    if (missing.length > 0) {
      return res.status(400).json({
        error: `Invalid file template. Missing required columns: ${missing.join(', ')}.`
      });
    }

    const tickerIdx = headers.indexOf('Ticker');
    const qtyIdx = headers.indexOf('Quantity');
    const buyPriceIdx = headers.indexOf('Buy Price');

    const parsedStocks = [];
    const errors = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row.length === 0 || (row.length === 1 && !row[0])) continue; // skip empty rows

      const ticker = row[tickerIdx] ? row[tickerIdx].toString().trim() : '';
      const qtyStr = row[qtyIdx] !== undefined ? row[qtyIdx] : '';
      const buyPriceStr = row[buyPriceIdx] !== undefined ? row[buyPriceIdx] : '';

      const rowNum = i + 1; // 1-indexed for excel user display

      if (!ticker) {
        errors.push(`Row ${rowNum}: 'Ticker' is missing.`);
        continue;
      }

      const qty = parseFloat(qtyStr);
      if (isNaN(qty) || qty <= 0) {
        errors.push(`Row ${rowNum}: 'Quantity' must be a valid number greater than 0 (found: "${qtyStr}").`);
        continue;
      }

      const buyPrice = parseFloat(buyPriceStr);
      if (isNaN(buyPrice) || buyPrice < 0) {
        errors.push(`Row ${rowNum}: 'Buy Price' must be a valid non-negative number (found: "${buyPriceStr}").`);
        continue;
      }

      parsedStocks.push({
        ticker,
        quantity: qty,
        buyPrice: buyPrice
      });
    }

    if (errors.length > 0) {
      return res.status(400).json({ error: 'Validation errors found in template data', details: errors });
    }

    res.json({ stocks: parsedStocks });
  } catch (err) {
    res.status(500).json({ error: `Failed to parse Excel file: ${err.message}` });
  }
});

app.listen(port, () => {
  console.log(`Backend server listening at http://localhost:${port}`);
});
