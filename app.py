import os
import re
import io
import json
import datetime
import time
import threading
import requests
from bs4 import BeautifulSoup
from flask import Flask, request, jsonify, send_file, render_template_string
import pandas as pd

app = Flask(__name__)

PORTFOLIO_FILE = os.path.join(os.path.dirname(__file__), 'portfolio.json')

def load_portfolio():
    if not os.path.exists(PORTFOLIO_FILE):
        return []
    try:
        with open(PORTFOLIO_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return []

def save_portfolio(data):
    try:
        with open(PORTFOLIO_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2)
    except Exception as e:
        print(f"Error saving portfolio: {e}")

USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'

def fetch_from_screener(ticker):
    url = f"https://www.screener.in/company/{ticker.upper().strip()}/"
    headers = {"User-Agent": USER_AGENT}
    res = requests.get(url, headers=headers, timeout=10)
    if res.status_code == 200:
        soup = BeautifulSoup(res.text, 'html.parser')
        # Search inside list items for Current Price
        for li in soup.find_all('li'):
            name_span = li.find('span', class_='name')
            if name_span and 'current price' in name_span.text.lower():
                val_span = li.find('span', class_='number')
                if val_span:
                    price_text = val_span.text.strip().replace(',', '')
                    return float(price_text), 'Screener'
        
        # Sibling match or regex fallback
        match = re.search(r'Current Price\s*.*?class="number">([\d,.]+)', res.text, re.IGNORECASE)
        if match:
            return float(match.group(1).replace(',', '')), 'Screener'
    
    raise Exception(f"Status {res.status_code} or price element not found")

def fetch_from_trendlyne(ticker):
    url = f"https://trendlyne.com/equity/{ticker.upper().strip()}/"
    headers = {"User-Agent": USER_AGENT}
    res = requests.get(url, headers=headers, timeout=10)
    if res.status_code == 200:
        soup = BeautifulSoup(res.text, 'html.parser')
        # Trendlyne often uses classes like ltp
        ltp_el = soup.find(class_='ltp')
        if ltp_el:
            cleaned = re.sub(r'[^\d.]', '', ltp_el.text)
            if cleaned:
                return float(cleaned), 'Trendlyne'
        
        # Search meta tags
        meta = soup.find('meta', attrs={'property': 'og:price:amount'}) or soup.find('meta', attrs={'name': 'twitter:data1'})
        if meta and meta.get('content'):
            cleaned = re.sub(r'[^\d.]', '', meta.get('content'))
            if cleaned:
                return float(cleaned), 'Trendlyne'
                
        # Search page text for price structure
        text_match = re.search(r'Share Price\s*.*?([\d,.]+)', res.text, re.IGNORECASE)
        if text_match:
            cleaned = text_match.group(1).replace(',', '')
            return float(cleaned), 'Trendlyne'
            
    raise Exception(f"Status {res.status_code} or price element not found")

@app.route('/api/update-prices', methods=['POST'])
def update_prices():
    data = request.json
    stocks = data.get('stocks', [])
    if not isinstance(stocks, list):
        return jsonify({"error": "stocks parameter must be an array"}), 400

    portfolio = load_portfolio()
    results = []
    
    for stock in stocks:
        ticker = stock.get('ticker', '').strip()
        if not ticker:
            continue

        price = None
        source = None
        error_msg = None

        try:
            price, source = fetch_from_screener(ticker)
        except Exception as e:
            try:
                price, source = fetch_from_trendlyne(ticker)
            except Exception as te:
                error_msg = f"Failed to fetch price from Screener ({str(e)}) and Trendlyne ({str(te)})."

        if price is not None:
            # Update loaded portfolio file entries matching this ticker
            matched = False
            for item in portfolio:
                if item.get('ticker', '').upper() == ticker.upper():
                    item['currentPrice'] = price
                    item['source'] = source
                    matched = True
            
            # If not present in file (e.g. out of sync), add it
            if not matched:
                portfolio.append({
                    "ticker": ticker,
                    "quantity": stock.get("quantity", 0),
                    "buyPrice": stock.get("buyPrice", 0),
                    "currentPrice": price,
                    "source": source
                })

            results.append({
                "ticker": ticker,
                "currentPrice": price,
                "source": source,
                "success": True
            })
        else:
            results.append({
                "ticker": ticker,
                "success": False,
                "error": error_msg
            })

    save_portfolio(portfolio)
    return jsonify({"results": results})

@app.route('/api/portfolio', methods=['GET', 'POST'])
def handle_portfolio():
    if request.method == 'GET':
        return jsonify(load_portfolio())
    else:
        data = request.json
        if not isinstance(data, list):
            return jsonify({"error": "Portfolio data must be an array"}), 400
        save_portfolio(data)
        return jsonify({"success": True})

@app.route('/api/suggestions', methods=['GET'])
def get_suggestions():
    q = request.args.get('q', '').strip()
    if not q:
        return jsonify([])
    try:
        url = f"https://www.screener.in/api/company/search/?q={q}"
        headers = {"User-Agent": USER_AGENT}
        res = requests.get(url, headers=headers, timeout=5)
        if res.status_code == 200:
            results = res.json()
            for item in results:
                company_url = item.get('url', '')
                parts = [p for p in company_url.split('/') if p]
                if len(parts) >= 2 and parts[0] == 'company':
                    item['code'] = parts[1].upper()
                else:
                    item['code'] = item.get('name', '').upper()
            return jsonify(results)
        return jsonify([])
    except Exception:
        return jsonify([])

@app.route('/api/template', methods=['GET'])
def download_template():
    df = pd.DataFrame([
        {"Ticker": "RELIANCE", "Quantity": 10, "Buy Price": 2450.50}
    ])
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Template')
    out.seek(0)
    return send_file(
        out,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="portfolio_template.xlsx"
    )

@app.route('/api/upload-template', methods=['POST'])
def upload_template():
    if 'file' not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    
    file = request.files['file']
    if not file.filename:
        return jsonify({"error": "No file selected"}), 400

    try:
        df = pd.read_excel(file, sheet_name=0)
        if df.empty:
            return jsonify({"error": "Uploaded file is empty"}), 400

        required_cols = ['Ticker', 'Quantity', 'Buy Price']
        headers = [str(c).strip() for c in df.columns]
        
        missing = [rc for rc in required_cols if rc not in headers]
        if missing:
            return jsonify({"error": f"Invalid template columns. Missing: {', '.join(missing)}"}), 400

        errors = []
        parsed_stocks = []

        for idx, row in df.iterrows():
            row_num = idx + 2 # excel row is 1-indexed, header is row 1
            
            ticker_val = row.get('Ticker')
            qty_val = row.get('Quantity')
            buy_price_val = row.get('Buy Price')

            # Skip fully blank rows
            if pd.isna(ticker_val) and pd.isna(qty_val) and pd.isna(buy_price_val):
                continue

            ticker = str(ticker_val).strip() if not pd.isna(ticker_val) else ''
            if not ticker:
                errors.append(f"Row {row_num}: 'Ticker' is missing.")
                continue

            try:
                qty = float(qty_val)
                if qty <= 0:
                    errors.append(f"Row {row_num}: 'Quantity' must be greater than 0 (found: '{qty_val}').")
                    continue
            except (ValueError, TypeError):
                errors.append(f"Row {row_num}: 'Quantity' must be a valid number (found: '{qty_val}').")
                continue

            try:
                buy_price = float(buy_price_val)
                if buy_price < 0:
                    errors.append(f"Row {row_num}: 'Buy Price' cannot be negative (found: '{buy_price_val}').")
                    continue
            except (ValueError, TypeError):
                errors.append(f"Row {row_num}: 'Buy Price' must be a valid number (found: '{buy_price_val}').")
                continue

            parsed_stocks.append({
                "ticker": ticker,
                "quantity": qty,
                "buyPrice": buy_price
            })

        if errors:
            return jsonify({"error": "Validation errors found in template data", "details": errors}), 400

        return jsonify({"stocks": parsed_stocks})

    except Exception as e:
        return jsonify({"error": f"Failed to parse Excel file: {str(e)}"}), 500

@app.route('/')
def index():
    # We will serve the index.html content here
    try:
        with open(os.path.join(os.path.dirname(__file__), 'templates', 'index.html'), 'r', encoding='utf-8') as f:
            html_content = f.read()
        return render_template_string(html_content)
    except FileNotFoundError:
        return "index.html template not created yet."

def daily_scheduler():
    last_run_date = None
    while True:
        now = datetime.datetime.now()
        # Daily EOD update runs at 17:00 (5:00 PM) local time
        if now.hour == 17 and now.date() != last_run_date:
            try:
                print("Running scheduled EOD price update...")
                portfolio = load_portfolio()
                if portfolio:
                    updated = False
                    for stock in portfolio:
                        ticker = stock.get('ticker')
                        if ticker:
                            price, source = None, None
                            try:
                                price, source = fetch_from_screener(ticker)
                            except Exception:
                                try:
                                    price, source = fetch_from_trendlyne(ticker)
                                except Exception:
                                    pass
                            if price is not None:
                                stock['currentPrice'] = price
                                stock['source'] = source
                                updated = True
                    if updated:
                        save_portfolio(portfolio)
                        print("Scheduled EOD stock prices updated and saved.")
                last_run_date = now.date()
            except Exception as e:
                print(f"Error in EOD daily scheduler: {e}")
        # Sleep for 10 minutes (600 seconds)
        time.sleep(600)

if __name__ == '__main__':
    # Start EOD scheduler in background
    threading.Thread(target=daily_scheduler, daemon=True).start()
    app.run(port=3000, debug=True)
