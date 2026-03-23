# LEAPS Scanner Pro

A professional LEAPS options scanner for S&P 500 stocks.

## Features
- Scan 503 S&P500 stocks for LEAPS call options
- Custom ticker scanning
- Watchlist management
- Portfolio tracker with live P&L
- P&L Simulator
- IV Rank (IVR), All 5 Greeks, Break-even analysis

## Local Development (Mac)

```bash
# Install dependencies
pip3 install flask yfinance pandas openpyxl curl_cffi certifi gunicorn

# Set Mac SSL bypass
export DISABLE_SSL_VERIFY=1

# Run
python3 app.py
```

Open http://localhost:5000

## Railway Deployment

1. Push this folder to a GitHub repository
2. Go to railway.app → New Project → Deploy from GitHub
3. Select your repository
4. Railway auto-detects Python and deploys
5. Set environment variable in Railway dashboard:
   - No SSL vars needed on Railway (Linux has proper certs)

## Environment Variables

| Variable | Value | When needed |
|---|---|---|
| `DISABLE_SSL_VERIFY` | `1` | Mac only — fixes SSL certificate errors |
| `PORT` | auto-set | Railway sets this automatically |
| `DATA_DIR` | `/tmp` | auto-set on Railway |

## Tech Stack
- Flask (Python web framework)
- yfinance (Yahoo Finance data)
- Black-Scholes Greeks calculator
- IV Rank calculator
- Gunicorn (production server)
