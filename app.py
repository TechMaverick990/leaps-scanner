#!/usr/bin/env python3
"""
LEAPS Scanner Pro — Flask Web App
Features: Scanner, Watchlist, Portfolio, P&L Simulator, IVR
Run:  python3 app.py
Open: http://localhost:5000
"""

# ═══════════════════════════════════════════════════════════════════
# SSL — MUST be before any network import
# ═══════════════════════════════════════════════════════════════════
import os, sys, subprocess, ssl, json, uuid
# SSL: On Mac set CURL_CA_BUNDLE="" to bypass cert issues.
# On Railway/Linux, certs work fine so we only set if explicitly requested.
if os.environ.get("DISABLE_SSL_VERIFY", "0") == "1":
    os.environ["CURL_CA_BUNDLE"] = ""
    os.environ["REQUESTS_CA_BUNDLE"] = ""
    os.environ["PYTHONHTTPSVERIFY"] = "0"
    ssl._create_default_https_context = ssl._create_unverified_context

# Dependencies installed via requirements.txt on Railway/cloud deployments
# For local use: pip install flask yfinance pandas openpyxl curl_cffi certifi gunicorn apscheduler

try:
    import curl_cffi.requests as _cffi
    _orig = _cffi.Session.request
    if os.environ.get("DISABLE_SSL_VERIFY", "0") == "1":
        def _patched(self,method,url,**kw): kw["verify"]=False; return _orig(self,method,url,**kw)
        _cffi.Session.request = _patched
        print("✓  curl_cffi SSL patch applied (Mac mode)")
    else:
        print("✓  curl_cffi loaded (Railway mode, SSL verification enabled)")
except Exception as _e:
    print(f"⚠  curl_cffi: {_e}")

import time, math, threading, warnings, smtplib, hashlib
from datetime import datetime, timedelta
from statistics import NormalDist
from io import BytesIO, StringIO
from pathlib import Path
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import csv

warnings.filterwarnings("ignore")
import yfinance as yf
import pandas as pd
from flask import Flask, render_template, jsonify, request, send_file, Response
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)

# ─── Data persistence ─────────────────────────────────────────────
# On Railway, only /tmp is writable. Locally uses current directory.
_DATA_DIR = Path(os.environ.get("DATA_DIR", "/tmp" if os.environ.get("RAILWAY_ENVIRONMENT") else "."))
DATA_FILE = _DATA_DIR / "leaps_data.json"

def _load():
    if DATA_FILE.exists():
        try:
            with open(DATA_FILE) as f: return json.load(f)
        except Exception: pass
    return {"watchlist":[],"portfolio":[],"saved_scans":[],"alerts":[],"settings":{"email_to":"","smtp_host":"smtp.gmail.com","smtp_port":587,"smtp_user":"","smtp_pass":"","schedule":"none"}}

def _save(data):
    with open(DATA_FILE,"w") as f: json.dump(data,f,indent=2,default=str)

# ─── S&P 500 Universe ─────────────────────────────────────────────
UNIVERSE = list(dict.fromkeys([
    "MMM","AOS","ABT","ABBV","ACN","ADBE","AMD","AES","AFL","A","APD","ABNB",
    "AKAM","ALB","ARE","ALGN","ALLE","LNT","ALL","GOOGL","GOOG","MO","AMZN","AMCR",
    "AEE","AAL","AEP","AXP","AIG","AMT","AWK","AMP","AME","AMGN","APH","ADI",
    "ANSS","AON","APA","APO","AAPL","AMAT","APTV","ACGL","ADM","ANET","AJG","AIZ",
    "T","ATO","ADSK","ADP","AZO","AVB","AVY","AXON","BKR","BALL","BAC","BK",
    "BBWI","BAX","BDX","WRB","BBY","TECH","BIIB","BLK","BX","BA","BKNG","BWA",
    "BSX","BMY","AVGO","BR","BRO","BF-B","BLDR","BG","CDNS","CZR","CPT","CPB",
    "COF","CAH","KMX","CCL","CARR","CTLT","CAT","CBOE","CBRE","CDW","CE","COR",
    "CNC","CNX","CDAY","CF","CRL","SCHW","CHTR","CVX","CMG","CB","CHD","CI",
    "CINF","CTAS","CSCO","C","CFG","CLX","CME","CMS","KO","CTSH","CL","CMCSA",
    "CAG","COP","ED","STZ","CEG","COO","CPRT","GLW","CPAY","CTVA","CSGP","COST",
    "CTRA","CRWD","CCI","CSX","CMI","CVS","DHI","DHR","DRI","DVA","DAY","DECK",
    "DE","DELL","DAL","DVN","DXCM","FANG","DLR","DFS","DG","DLTR","D","DPZ",
    "DOV","DOW","DTE","DUK","DD","EMN","ETN","EBAY","ECL","EIX","EW","EA","ELV",
    "EMR","ENPH","ETR","EOG","EPAM","EQT","EFX","EQIX","EQR","ESS","EL","ETSY",
    "EG","EVRG","ES","EXC","EXPD","EXPE","EXR","XOM","FFIV","FDS","FICO","FAST",
    "FRT","FDX","FIS","FITB","FSLR","FE","FI","FMC","F","FTNT","FTV","FOXA",
    "FOX","BEN","FCX","GRMN","IT","GE","GEHC","GEN","GNRC","GD","GIS","GM",
    "GPC","GILD","GPN","GL","GDDY","GS","HAL","HIG","HAS","HCA","DOC","HSIC",
    "HSY","HES","HPE","HLT","HOLX","HD","HON","HRL","HST","HWM","HPQ","HUBB",
    "HUM","HBAN","HII","IBM","IEX","IDXX","ITW","INCY","IR","PODD","INTC","ICE",
    "IFF","IP","IPG","INTU","ISRG","IVZ","INVH","IQV","IRM","JBHT","JBL","JKHY",
    "J","JNJ","JCI","JPM","JNPR","K","KVUE","KDP","KEY","KEYS","KMB","KIM",
    "KMI","KKR","KLAC","KHC","KR","LHX","LH","LRCX","LW","LVS","LDOS","LEN",
    "LLY","LIN","LYV","LKQ","LMT","L","LOW","LULU","LYB","MTB","MRO","MPC",
    "MKTX","MAR","MMC","MLM","MAS","MA","MTCH","MKC","MCD","MCK","MDT","MRK",
    "META","MET","MTD","MGM","MCHP","MU","MSFT","MAA","MRNA","MHK","MOH","TAP",
    "MDLZ","MPWR","MNST","MCO","MS","MOS","MSI","MSCI","NDAQ","NTAP","NWS","NWSA",
    "NEM","NFLX","NWL","NI","NDSN","NSC","NTRS","NOC","NCLH","NRG","NUE","NVR",
    "NVDA","NKE","O","OXY","ODFL","OMC","ON","OKE","ORCL","PCAR","PKG","PLTR",
    "PANW","PARA","PH","PAYX","PAYC","PYPL","PNR","PEP","PFE","PCG","PM","PSX",
    "PNW","PNC","POOL","PPG","PPL","PFG","PG","PGR","PLD","PRU","PEG","PTC",
    "PSA","PHM","PWR","QCOM","DGX","RL","RJF","RTX","REG","REGN","RF","RSG",
    "RMD","RVTY","ROK","ROL","ROP","ROST","RCL","SPGI","CRM","SBAC","SLB","STX",
    "SRE","NOW","SHW","SPG","SWKS","SJM","SNA","SOLV","SO","LUV","SWK","SBUX",
    "STT","STLD","STE","SYK","SMCI","SYF","SNPS","SYY","TMUS","TROW","TTWO",
    "TPR","TRGP","TGT","TEL","TDY","TFX","TER","TSLA","TXN","TXT","TMO","TJX",
    "TSCO","TT","TDG","TRV","TRMB","TFC","TYL","TSN","USB","UBER","UDR","ULTA",
    "UNP","UAL","UPS","URI","UNH","UHS","VLO","VTR","VLTO","VRSN","VRSK","VZ",
    "VRTX","VTRS","VICI","V","VMC","WAB","WBA","WMT","WBD","WM","WAT","WEC",
    "WFC","WELL","WST","WDC","WY","WHR","WMB","WTW","GWW","WYNN","XEL","XYL",
    "YUM","ZBRA","ZBH","ZTS",
]))

# ─── Scan state ───────────────────────────────────────────────────
_lock  = threading.Lock()
_state = {
    "running":False,"done":False,"progress":0,"total":len(UNIVERSE),
    "current":"","results":[],"filtered":0,"log":[],"error":None,
}

# ═══════════════════════════════════════════════════════════════════
# BLACK-SCHOLES GREEKS
# ═══════════════════════════════════════════════════════════════════
_R = 0.045

def _d1d2(S,K,T,sigma):
    if T<=0 or sigma<=0 or S<=0 or K<=0: return None,None
    try:
        d1=(math.log(S/K)+(_R+0.5*sigma**2)*T)/(sigma*math.sqrt(T))
        return d1, d1-sigma*math.sqrt(T)
    except: return None,None

def _npdf(x): return math.exp(-0.5*x*x)/math.sqrt(2*math.pi)

def _delta(S,K,T,sigma=0.25):
    d1,_=_d1d2(S,K,T,sigma)
    if d1 is None: return 0.0
    return round(NormalDist().cdf(d1),4)

def _gamma(S,K,T,sigma=0.25):
    d1,_=_d1d2(S,K,T,sigma)
    if d1 is None: return 0.0
    try: return round(_npdf(d1)/(S*sigma*math.sqrt(T)),6)
    except: return 0.0

def _theta(S,K,T,sigma=0.25):
    d1,d2=_d1d2(S,K,T,sigma)
    if d1 is None: return 0.0
    try:
        nd=NormalDist()
        t1=-(S*_npdf(d1)*sigma)/(2*math.sqrt(T))
        t2=-_R*K*math.exp(-_R*T)*nd.cdf(d2)
        return round((t1+t2)/365,4)
    except: return 0.0

def _vega(S,K,T,sigma=0.25):
    d1,_=_d1d2(S,K,T,sigma)
    if d1 is None: return 0.0
    try: return round(S*_npdf(d1)*math.sqrt(T)/100,4)
    except: return 0.0

def _rho(S,K,T,sigma=0.25):
    _,d2=_d1d2(S,K,T,sigma)
    if d2 is None: return 0.0
    try: return round(K*T*math.exp(-_R*T)*NormalDist().cdf(d2)/100,4)
    except: return 0.0

def _bs_call_price(S,K,T,sigma):
    """Theoretical call price from Black-Scholes."""
    d1,d2=_d1d2(S,K,T,sigma)
    if d1 is None: return max(0.0,S-K)
    nd=NormalDist()
    return S*nd.cdf(d1) - K*math.exp(-_R*T)*nd.cdf(d2)

def _calc_iv(S,K,T,market_price):
    """Back-calculate IV from market price using bisection."""
    if not market_price or market_price<=0 or T<=0: return None
    intrinsic=max(0.0,S-K*math.exp(-_R*T))
    if market_price < intrinsic*0.98: return None
    lo,hi=0.01,5.0
    for _ in range(100):
        mid=(lo+hi)/2
        price_mid=_bs_call_price(S,K,T,mid)
        if abs(price_mid-market_price)<0.001: return round(mid,4)
        if price_mid<market_price: lo=mid
        else: hi=mid
    result=(lo+hi)/2
    return round(result,4) if 0.01<result<4.9 else None

# ═══════════════════════════════════════════════════════════════════
# IV RANK (IVR)
# ═══════════════════════════════════════════════════════════════════
def _calc_ivr(ticker, current_iv):
    """
    IV Rank: where does current IV sit in its 52-week range?
    Uses 30-day rolling historical volatility as a proxy.
    Returns 0-100 (0=lowest IV seen, 100=highest IV seen).
    """
    try:
        hist = yf.Ticker(ticker).history(period="1y")
        if hist.empty or len(hist) < 30: return None
        returns = hist["Close"].pct_change().dropna()
        hvs = (returns.rolling(30).std() * math.sqrt(252)).dropna()
        if hvs.empty: return None
        hv_min, hv_max = float(hvs.min()), float(hvs.max())
        if hv_max - hv_min < 0.001: return 50
        iv_val = current_iv if current_iv and current_iv > 0 else float(hvs.iloc[-1])
        ivr = round((iv_val - hv_min) / (hv_max - hv_min) * 100, 1)
        return max(0.0, min(100.0, ivr))
    except Exception:
        return None

# ═══════════════════════════════════════════════════════════════════
# SCORING
# ═══════════════════════════════════════════════════════════════════
# ─── Earnings awareness ──────────────────────────────────────────
def _get_earnings(ticker):
    """Return next earnings date as string or None. Flags if within 60 days."""
    try:
        tk = yf.Ticker(ticker)
        cal = tk.calendar
        if cal is None: return None, False
        # yfinance returns calendar as dict or DataFrame
        if hasattr(cal, 'columns'):  # DataFrame
            dates = [str(cal.iloc[0, c]) for c in range(cal.shape[1]) if 'Earnings Date' in str(cal.index)]
            if not dates: return None, False
            earn_str = dates[0]
        elif isinstance(cal, dict):
            earn = cal.get('Earnings Date', cal.get('earningsDate', []))
            if not earn: return None, False
            earn_str = str(earn[0] if isinstance(earn, list) else earn)
        else:
            return None, False
        earn_str = earn_str[:10]  # keep YYYY-MM-DD
        earn_dt  = datetime.strptime(earn_str, '%Y-%m-%d')
        days_to  = (earn_dt - datetime.today()).days
        near     = 0 <= days_to <= 60
        return earn_str, near
    except Exception:
        return None, False

def _expiry_window(min_days=365, max_days=730):
    today=datetime.today()
    return today+timedelta(days=min_days), today+timedelta(days=max_days)

def _pick_expiry(exps, min_days=365, max_days=730):
    lo,hi=_expiry_window(min_days,max_days)
    ok=[]
    for e in exps:
        try:
            d=datetime.strptime(e,"%Y-%m-%d")
            if lo<=d<=hi: ok.append((d,e))
        except ValueError: pass
    return sorted(ok)[0][1] if ok else None

def _strike(price):
    raw=price*0.80; step=5 if price>=50 else 1
    return round(raw/step)*step

def _iv_sc(iv):
    if not iv or iv<=0: return 5
    for lim,sc in [(0.15,10),(0.20,9),(0.25,8),(0.30,7),(0.35,6),
                   (0.40,5),(0.50,4),(0.60,3),(0.75,2)]:
        if iv<lim: return sc
    return 1

def _liq_sc(v,oi,sp):
    s=5
    if v:  s+=2 if v>5000 else 1 if v>1000 else(-1 if v<100 else 0)
    if oi: s+=2 if oi>10000 else 1 if oi>2000 else(-1 if oi<500 else 0)
    if sp: s+=1 if sp<0.02 else(-2 if sp>0.20 else(-1 if sp>0.10 else 0))
    return max(1,min(10,s))

def _trend_sc(info):
    s=5
    try:
        c=info.get("currentPrice") or info.get("regularMarketPrice") or 0
        h=info.get("fiftyTwoWeekHigh") or 0
        l=info.get("fiftyTwoWeekLow")  or 0
        tgt=info.get("targetMeanPrice") or 0
        rec=info.get("recommendationMean",3) or 3
        if c and h:
            p=(c-h)/h
            s+=2 if p>-0.05 else 1 if p>-0.15 else(-2 if p<-0.35 else(-1 if p<-0.25 else 0))
        if c and l and h and (h-l)>0:
            pos=(c-l)/(h-l); s+=1 if pos>0.75 else(-1 if pos<0.30 else 0)
        if c and tgt:
            up=(tgt-c)/c; s+=2 if up>0.25 else 1 if up>0.10 else(-2 if up<0 else 0)
        s+=1 if rec<1.8 else(-2 if rec>3.5 else(-1 if rec>2.8 else 0))
    except: pass
    return max(1,min(10,s))

def _conv_sc(info):
    s=5
    try:
        b=info.get("beta",1.0) or 1.0
        m=info.get("profitMargins",0) or 0
        cap=info.get("marketCap",0) or 0
        fcf=info.get("freeCashflow",0) or 0
        roe=info.get("returnOnEquity",0) or 0
        s+=2 if cap>1e12 else 1 if cap>2e11 else(-1 if cap<1e10 else 0)
        s+=2 if m>0.30 else 1 if m>0.15 else(-2 if m<0 else(-1 if m<0.05 else 0))
        s+=1 if b<0.8 else(-2 if b>2.5 else(-1 if b>1.8 else 0))
        s+=1 if fcf>0 else 0
        s+=1 if roe>0.25 else(-1 if roe<0 else 0)
    except: pass
    return max(1,min(10,s))

def _overall(a,b,c,d): return round(a*0.20+b*0.20+c*0.35+d*0.25,1)
def _rating(sc): return "STRONG BUY" if sc>=8.5 else "BUY" if sc>=7.0 else "HOLD" if sc>=5.5 else "AVOID"

# ═══════════════════════════════════════════════════════════════════
# CORE FETCH
# ═══════════════════════════════════════════════════════════════════
def fetch_leaps(ticker, filt, retries=2):
    min_days = filt.get("min_days", 365)
    max_days = filt.get("max_days", 730)
    for attempt in range(retries+1):
        try:
            tk=yf.Ticker(ticker)
            info=tk.info or {}
            price=(info.get("currentPrice") or info.get("regularMarketPrice")
                   or info.get("previousClose"))
            if not price or price<=0:
                h=tk.history(period="2d")
                price=float(h["Close"].iloc[-1]) if not h.empty else None
            if not price: return None,"no price"

            exps=tk.options
            if not exps: return None,"no options"
            exp=_pick_expiry(list(exps), min_days, max_days)
            if not exp: return None,f"no expiry in {min_days}-{max_days}d window"

            chain=tk.option_chain(exp)
            calls=chain.calls.copy()
            if calls.empty: return None,"empty chain"

            target_k=_strike(price)
            calls["_d"]=(calls["strike"]-target_k).abs()
            row=calls.nsmallest(1,"_d").iloc[0]

            strike=float(row["strike"])
            bid=float(row.get("bid",0) or 0)
            ask=float(row.get("ask",0) or 0)
            last=float(row.get("lastPrice",0) or 0)
            _raw_iv=row.get("impliedVolatility")
            try:
                _raw_iv=float(_raw_iv)
                if _raw_iv!=_raw_iv: _raw_iv=0.0
            except (TypeError,ValueError):
                _raw_iv=0.0

            vol=int(row.get("volume",0) or 0)
            oi=int(row.get("openInterest",0) or 0)
            itm_f=bool(row.get("inTheMoney",False))
            prem=round((bid+ask)/2,2) if bid>0 and ask>0 else(round(last,2) if last>0 else None)
            sp=((ask-bid)/ask) if ask>0 else None
            T=max((datetime.strptime(exp,"%Y-%m-%d")-datetime.today()).days/365,0.01)

            # IV with back-calculation fallback
            if _raw_iv and _raw_iv>0.001:
                iv=_raw_iv
            else:
                iv=_calc_iv(price,strike,T,prem) or 0.0

            sig=iv if iv>0 else 0.25
            delta=_delta(price,strike,T,sigma=sig)
            gamma=_gamma(price,strike,T,sigma=sig)
            theta=_theta(price,strike,T,sigma=sig)
            vega =_vega (price,strike,T,sigma=sig)
            rho  =_rho  (price,strike,T,sigma=sig)
            days=int(T*365)
            iv_pct=round(iv*100,1) if iv and iv>0 else None

            # Hard filters
            fails=[]
            if iv_pct and iv_pct>filt.get("max_iv",30):  fails.append(f"IV {iv_pct}%>{filt.get('max_iv',30)}%")
            if delta<filt.get("min_delta",0.70):           fails.append(f"Delta {delta:.3f}<{filt.get('min_delta',0.70)}")
            if days<min_days:                              fails.append(f"{days}d<{min_days}d")
            if oi<filt.get("min_oi",100):                 fails.append(f"OI {oi}<{filt.get('min_oi',100)}")
            if fails: return None," | ".join(fails)

            # IVR — IV Rank (52-week)
            ivr=_calc_ivr(ticker, iv)

            ivs=_iv_sc(iv if iv and iv>0 else None)
            lis=_liq_sc(vol,oi,sp)
            trs=_trend_sc(info)
            cos=_conv_sc(info)
            ov=_overall(ivs,lis,trs,cos); rt=_rating(ov)

            cap=info.get("marketCap",0) or 0
            tgt=info.get("targetMeanPrice") or None
            up=round(((tgt-price)/price*100),1) if tgt and price else None
            be_price=round(strike+prem,2) if prem else None
            be_pct=round((be_price-price)/price*100,1) if be_price and price else None

            intr=lr=sr=lm=None
            if tgt and prem and prem>0:
                intr=max(0.0,tgt-strike)
                lr=round((intr-prem)/prem*100,1)
                sr=round((tgt-price)/price*100,1) if price>0 else None
                lm=round(lr/sr,1) if sr and sr!=0 else None
            # Earnings
            earn_date,earn_near=_get_earnings(ticker)

            return {
                "ticker":ticker,"name":info.get("shortName",ticker),
                "sector":info.get("sector","Unknown"),
                "price":round(price,2),
                "hi52":info.get("fiftyTwoWeekHigh"),
                "lo52":info.get("fiftyTwoWeekLow"),
                "mktcap":round(cap/1e9,1) if cap else None,
                "beta":round(info.get("beta",0) or 0,2),
                "pe":round(info.get("trailingPE",0) or 0,1),
                "margin":round((info.get("profitMargins",0) or 0)*100,1),
                "analyst_tgt":round(tgt,2) if tgt else None,
                "upside":up,"rec":(info.get("recommendationKey","") or "").upper(),
                "expiry":exp,"days":days,"strike":strike,
                "pct_itm":round((price-strike)/price*100,1),
                "bid":round(bid,2) if bid else None,
                "ask":round(ask,2) if ask else None,
                "premium":prem,
                "cost":round(prem*100,0) if prem else None,
                "iv":iv_pct,"ivr":ivr,"delta":delta,
                "gamma":gamma,"theta":round(theta,4),
                "vega":round(vega,4),"rho":round(rho,4),
                "volume":vol,"oi":oi,
                "spread":round(sp*100,1) if sp else None,"itm":itm_f,
                "iv_score":ivs,"liq_score":lis,"trend_score":trs,"conv_score":cos,
                "score":ov,"rating":rt,
                "be_price":be_price,"be_pct":be_pct,
                "intrinsic_at_tgt":round(intr,2) if intr is not None else None,
                "earn_date":earn_date,"earn_near":earn_near,"leaps_return":lr,"stock_return":sr,"leverage_mult":lm,
            }, None

        except Exception as exc:
            if attempt<retries: time.sleep(1.5)
            else: return None,f"{type(exc).__name__}: {str(exc)[:100]}"
    return None,"unknown error"

# ─── Background scan ──────────────────────────────────────────────
def _run_scan(tickers, filt):
    with _lock:
        _state.update({"running":True,"done":False,"progress":0,"total":len(tickers),
                        "results":[],"filtered":0,"log":[],"error":None})
    results=[]; filtered=0
    for i,ticker in enumerate(tickers):
        with _lock:
            if not _state["running"]: break
            _state["current"]=ticker; _state["progress"]=i
        data,reason=fetch_leaps(ticker,filt)
        with _lock:
            if data:
                results.append(data)
                _state["results"]=sorted(results,key=lambda x:x["score"],reverse=True)
                _state["log"].append({"ticker":ticker,"status":"pass",
                    "msg":f"Score {data['score']} | {data['rating']} | IVR {data.get('ivr','?')}"})
            else:
                filtered+=1; _state["filtered"]=filtered
                _state["log"].append({"ticker":ticker,"status":"fail","msg":reason or "filtered"})
        time.sleep(0.3)
    with _lock:
        _state["running"]=False; _state["done"]=True; _state["progress"]=len(tickers)

# ═══════════════════════════════════════════════════════════════════
# ROUTES — PAGES
# ═══════════════════════════════════════════════════════════════════
# ─── Scheduler ───────────────────────────────────────────────────
try:
    from apscheduler.schedulers.background import BackgroundScheduler
    from apscheduler.triggers.cron import CronTrigger
    _scheduler = BackgroundScheduler(daemon=True)
    _scheduler.start()
    print('✓ Scheduler started')
except Exception as _se:
    _scheduler = None
    print(f'⚠ Scheduler unavailable: {_se}')

def _send_email(to_addr, subject, html_body, settings):
    """Send HTML email via SMTP."""
    try:
        msg = MIMEMultipart('alternative')
        msg['Subject'] = subject
        msg['From']    = settings.get('smtp_user','LEAPS Scanner')
        msg['To']      = to_addr
        msg.attach(MIMEText(html_body,'html'))
        smtp_host = settings.get('smtp_host','smtp.gmail.com')
        smtp_port = int(settings.get('smtp_port',587))
        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as srv:
            srv.ehlo(); srv.starttls(); srv.ehlo()
            srv.login(settings.get('smtp_user',''), settings.get('smtp_pass',''))
            srv.sendmail(settings.get('smtp_user',''), to_addr, msg.as_string())
        return True, None
    except Exception as e:
        return False, str(e)

def _build_scan_email(results, scan_name='LEAPS Scan'):
    """Build HTML email body from scan results."""
    rows=''.join([
        f'<tr><td style="padding:8px;border:1px solid #1e2d45;font-family:monospace;color:#38bdf8">'
        f'{r["ticker"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">{r["name"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">{r["rating"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">{r["score"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">{r.get("ivr","--")}%</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">${r["strike"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45">{r["expiry"]}</td>'
        f'<td style="padding:8px;border:1px solid #1e2d45;color:#fbbf24">${r.get("premium","--")}</td>'
        f'</tr>'
        for r in results[:30]
    ])
    return f'''<html><body style="background:#080c14;color:#e2e8f0;font-family:sans-serif;padding:24px">
    <h2 style="color:#38bdf8;font-family:monospace">LEAPS Scanner — {scan_name}</h2>
    <p style="color:#94a3b8">Scan completed: {datetime.today().strftime("%B %d, %Y %H:%M")}</p>
    <p style="color:#94a3b8">Qualifying stocks found: <strong style="color:#34d399">{len(results)}</strong></p>
    <table style="border-collapse:collapse;width:100%;margin-top:16px">
    <thead><tr style="background:#161f30">
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Ticker</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Name</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Rating</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Score</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">IVR</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Strike</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Expiry</th>
    <th style="padding:10px;border:1px solid #1e2d45;color:#38bdf8">Premium</th>
    </tr></thead><tbody>{rows}</tbody></table>
    <p style="color:#475569;margin-top:24px;font-size:11px">Educational purposes only. Not financial advice.</p>
    </body></html>'''

def _scheduled_scan(scan_id):
    """Run a saved scan and send email alert."""
    data = _load()
    scan = next((s for s in data.get('saved_scans',[]) if s['id']==scan_id), None)
    if not scan: return
    settings = data.get('settings',{})
    to_addr  = settings.get('email_to','')
    filt = scan.get('filters', {})
    mode = scan.get('mode','sp500')
    if mode == 'watchlist': tickers=[w['ticker'] for w in data.get('watchlist',[])]
    elif mode == 'custom':  tickers=[t.strip().upper() for t in scan.get('custom_tickers','').replace(',',' ').split() if t.strip()]
    else:                   tickers = UNIVERSE
    results=[]; filtered=0
    for ticker in tickers:
        r,_ = fetch_leaps(ticker, filt)
        if r: results.append(r)
        time.sleep(0.3)
    results = sorted(results, key=lambda x: x['score'], reverse=True)
    # Update last_run
    for s in data.get('saved_scans',[]):
        if s['id']==scan_id:
            s['last_run'] = datetime.today().strftime('%Y-%m-%d %H:%M')
            s['last_count'] = len(results)
    _save(data)
    # Send email
    if to_addr and settings.get('smtp_user'):
        html = _build_scan_email(results, scan.get('name','Scheduled Scan'))
        _send_email(to_addr, f"LEAPS Alert: {scan.get('name','Scan')} — {len(results)} results", html, settings)

def _register_scan_schedule(scan):
    """Register or update APScheduler job for a saved scan."""
    if not _scheduler: return
    job_id = 'scan_' + scan['id']
    try: _scheduler.remove_job(job_id)
    except Exception: pass
    sched = scan.get('schedule','none')
    if sched == 'daily':
        _scheduler.add_job(_scheduled_scan, 'cron', hour=7, minute=0, args=[scan['id']], id=job_id)
    elif sched == 'weekly':
        _scheduler.add_job(_scheduled_scan, 'cron', day_of_week='mon', hour=7, minute=0, args=[scan['id']], id=job_id)

# Re-register all scheduled scans on startup
for _s in _load().get('saved_scans',[]):
    _register_scan_schedule(_s)

@app.route("/")
def index(): return render_template("index.html")

# ═══════════════════════════════════════════════════════════════════
# ROUTES — SCANNER
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/test")
def api_test():
    try:
        info=yf.Ticker("AAPL").info or {}
        price=info.get("currentPrice") or info.get("regularMarketPrice")
        if price: return jsonify({"ok":True,"msg":f"Yahoo Finance connected — AAPL ${price}"})
        return jsonify({"ok":False,"msg":"Response received but no price data"})
    except Exception as e:
        return jsonify({"ok":False,"msg":f"{type(e).__name__}: {str(e)[:150]}"})

@app.route("/api/scan/start",methods=["POST"])
def scan_start():
    with _lock:
        if _state["running"]: return jsonify({"error":"Scan already running"}),400
    b=request.get_json(silent=True) or {}
    filt={
        "max_iv":    float(b.get("max_iv",30.0)),
        "min_delta": float(b.get("min_delta",0.70)),
        "min_days":  int(b.get("min_days",365)),
        "max_days":  int(b.get("max_days",730)),
        "min_oi":    int(b.get("min_oi",100)),
    }
    # Determine which tickers to scan
    mode = b.get("mode","sp500")  # sp500 | custom | watchlist
    if mode == "custom":
        raw = b.get("custom_tickers","")
        tickers = [t.strip().upper() for t in raw.replace(",","  ").split() if t.strip()]
        if not tickers: return jsonify({"error":"No valid tickers provided"}),400
    elif mode == "watchlist":
        data = _load()
        tickers = [w["ticker"] for w in data.get("watchlist",[])]
        if not tickers: return jsonify({"error":"Watchlist is empty"}),400
    else:
        tickers = UNIVERSE

    threading.Thread(target=_run_scan,args=(tickers,filt),daemon=True).start()
    return jsonify({"status":"started","total":len(tickers)})

@app.route("/api/scan/stop",methods=["POST"])
def scan_stop():
    with _lock: _state["running"]=False
    return jsonify({"status":"stopped"})

@app.route("/api/scan/status")
def scan_status():
    with _lock:
        return jsonify({k:_state[k] for k in
            ["running","done","progress","total","current","filtered","error"]} |
            {"results":_state["results"],"log":_state["log"][-50:],"filtered":_state["filtered"]})

# ═══════════════════════════════════════════════════════════════════
# ROUTES — WATCHLIST
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/watchlist", methods=["GET"])
def watchlist_get():
    return jsonify(_load().get("watchlist",[]))

@app.route("/api/watchlist/add", methods=["POST"])
def watchlist_add():
    b=request.get_json(silent=True) or {}
    ticker=b.get("ticker","").strip().upper()
    note  =b.get("note","").strip()
    if not ticker: return jsonify({"error":"No ticker"}),400
    data=_load()
    wl=data.get("watchlist",[])
    if any(w["ticker"]==ticker for w in wl):
        return jsonify({"error":f"{ticker} already in watchlist"}),400
    # Quick name lookup
    try:
        info=yf.Ticker(ticker).info or {}
        name=info.get("shortName",ticker)
        sector=info.get("sector","Unknown")
    except Exception:
        name=ticker; sector="Unknown"
    entry={"id":str(uuid.uuid4())[:8],"ticker":ticker,"name":name,
           "sector":sector,"note":note,"added":datetime.today().strftime("%Y-%m-%d")}
    wl.append(entry)
    data["watchlist"]=wl; _save(data)
    return jsonify({"status":"added","entry":entry})

@app.route("/api/watchlist/remove", methods=["POST"])
def watchlist_remove():
    b=request.get_json(silent=True) or {}
    ticker=b.get("ticker","").strip().upper()
    data=_load()
    data["watchlist"]=[w for w in data.get("watchlist",[]) if w["ticker"]!=ticker]
    _save(data)
    return jsonify({"status":"removed"})

# ═══════════════════════════════════════════════════════════════════
# ROUTES — PORTFOLIO
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/portfolio", methods=["GET"])
def portfolio_get():
    data=_load()
    positions=data.get("portfolio",[])
    # Enrich with current price for live P&L
    enriched=[]
    for pos in positions:
        p=dict(pos)
        try:
            info=yf.Ticker(pos["ticker"]).info or {}
            curr=info.get("currentPrice") or info.get("regularMarketPrice") or 0
            if curr:
                strike=pos.get("strike",0)
                prem_paid=pos.get("premium_paid",0)
                contracts=pos.get("contracts",1)
                exp=pos.get("expiry","")
                if exp:
                    T=max((datetime.strptime(exp,"%Y-%m-%d")-datetime.today()).days/365,0.01)
                    iv=pos.get("iv_at_entry",0.25) or 0.25
                    curr_val=_bs_call_price(curr,strike,T,iv)
                    pnl=(curr_val-prem_paid)*contracts*100
                    pnl_pct=round((curr_val-prem_paid)/prem_paid*100,1) if prem_paid>0 else 0
                    p["current_price"]=round(curr,2)
                    p["current_option_val"]=round(curr_val,2)
                    p["pnl"]=round(pnl,0)
                    p["pnl_pct"]=pnl_pct
                    p["days_left"]=int(T*365)
        except Exception: pass
        enriched.append(p)
    return jsonify(enriched)

@app.route("/api/portfolio/add", methods=["POST"])
def portfolio_add():
    b=request.get_json(silent=True) or {}
    required=["ticker","strike","expiry","contracts","premium_paid"]
    for r in required:
        if not b.get(r): return jsonify({"error":f"Missing: {r}"}),400
    ticker=b["ticker"].strip().upper()
    try:
        info=yf.Ticker(ticker).info or {}
        name=info.get("shortName",ticker)
        sector=info.get("sector","Unknown")
        curr=info.get("currentPrice") or info.get("regularMarketPrice") or 0
    except Exception:
        name=ticker; sector="Unknown"; curr=0
    entry={
        "id":           str(uuid.uuid4())[:8],
        "ticker":       ticker,
        "name":         name,
        "sector":       sector,
        "entry_date":   b.get("entry_date",datetime.today().strftime("%Y-%m-%d")),
        "expiry":       b["expiry"],
        "strike":       float(b["strike"]),
        "contracts":    int(b["contracts"]),
        "premium_paid": float(b["premium_paid"]),
        "total_cost":   round(float(b["premium_paid"])*int(b["contracts"])*100,2),
        "iv_at_entry":  float(b.get("iv_at_entry",0.25)),
        "price_at_entry": round(float(curr),2) if curr else None,
        "notes":        b.get("notes",""),
    }
    data=_load()
    data.setdefault("portfolio",[]).append(entry)
    _save(data)
    return jsonify({"status":"added","entry":entry})

@app.route("/api/portfolio/remove", methods=["POST"])
def portfolio_remove():
    b=request.get_json(silent=True) or {}
    pid=b.get("id","")
    data=_load()
    data["portfolio"]=[p for p in data.get("portfolio",[]) if p.get("id")!=pid]
    _save(data)
    return jsonify({"status":"removed"})

# ═══════════════════════════════════════════════════════════════════
# ROUTES — P&L SIMULATOR
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/simulator", methods=["POST"])
def simulator():
    b=request.get_json(silent=True) or {}
    try:
        S     = float(b.get("price",100))
        K     = float(b.get("strike",80))
        T_orig= float(b.get("days",500))/365
        iv    = float(b.get("iv",0.25))
        prem  = float(b.get("premium",20))
        sigma = iv if iv>0 else 0.25

        # Stock price range: 60% to 140% of current
        steps=15
        prices=[round(S*(0.60+i*(0.80/steps)),2) for i in range(steps+1)]

        # Time points: every 10% of remaining time, plus expiry
        time_fracs=[1.0,0.9,0.8,0.7,0.6,0.5,0.4,0.3,0.2,0.1,0.0]
        grid=[]
        for frac in time_fracs:
            T_rem=T_orig*frac
            days_left=int(T_rem*365)
            row_data=[]
            for p in prices:
                if T_rem<=0.001:
                    val=max(0.0,p-K)
                else:
                    val=_bs_call_price(p,K,T_rem,sigma)
                pnl_per_share=round(val-prem,2)
                pnl_contract =round(pnl_per_share*100,0)
                pnl_pct      =round(pnl_per_share/prem*100,1) if prem>0 else 0
                row_data.append({
                    "val":    round(val,2),
                    "pnl":    pnl_contract,
                    "pct":    pnl_pct,
                    "profit": pnl_per_share>0,
                })
            grid.append({"days_left":days_left,"frac":frac,"cells":row_data})

        # Break-even at expiry
        be=round(K+prem,2)
        be_pct=round((be-S)/S*100,1)

        # Current option value
        curr_val=round(_bs_call_price(S,K,T_orig,sigma),2)

        return jsonify({
            "ok":True,"prices":prices,"grid":grid,
            "break_even":be,"be_pct":be_pct,
            "current_val":curr_val,"current_pnl":round((curr_val-prem)*100,0),
        })
    except Exception as e:
        return jsonify({"ok":False,"error":str(e)}),400

# ═══════════════════════════════════════════════════════════════════
# ROUTES — TICKER INFO (for simulator autofill)
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/ticker_info/<ticker>")
def ticker_info(ticker):
    try:
        tk=yf.Ticker(ticker.upper())
        info=tk.info or {}
        price=info.get("currentPrice") or info.get("regularMarketPrice") or 0
        exps=tk.options or []
        exp=_pick_expiry(list(exps))
        strike=round(price*0.80/5)*5 if price>=50 else round(price*0.80)
        return jsonify({
            "ok":True,"ticker":ticker.upper(),
            "name":info.get("shortName",ticker.upper()),
            "price":round(float(price),2) if price else None,
            "expiry":exp,"strike":strike,
            "iv":round(float(info.get("impliedVolatility",0.25) or 0.25)*100,1),
        })
    except Exception as e:
        return jsonify({"ok":False,"error":str(e)}),400

# ═══════════════════════════════════════════════════════════════════
# ROUTES — TICKER TAPE
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/ticker")
def api_ticker():
    TAPE=["AAPL","MSFT","NVDA","GOOGL","META","AMZN","TSLA","JPM","V","MA",
          "AVGO","LLY","UNH","GS","HD","COST","NFLX","CRM","AMD","ORCL"]
    out=[]
    for sym in TAPE:
        try:
            fi=yf.Ticker(sym).fast_info
            px=round(float(fi.last_price),2) if fi.last_price else None
            prev=round(float(fi.previous_close),2) if fi.previous_close else None
            chg=round(px-prev,2) if px and prev else None
            pct=round(chg/prev*100,2) if chg and prev else None
            out.append({"ticker":sym,"price":px,"change":chg,"changePct":pct,"up":(pct or 0)>=0})
        except: out.append({"ticker":sym,"price":None,"change":None,"changePct":None,"up":True})
        time.sleep(0.05)
    return jsonify(out)

# ═══════════════════════════════════════════════════════════════════
# ROUTES — EXPORTS
# ═══════════════════════════════════════════════════════════════════
@app.route("/api/export/csv")
def export_csv():
    with _lock: rows=list(_state["results"])
    if not rows: return jsonify({"error":"No results"}),400
    si=StringIO(); w=csv.DictWriter(si,fieldnames=list(rows[0].keys()),extrasaction="ignore")
    w.writeheader(); w.writerows(rows)
    return Response(si.getvalue(),mimetype="text/csv",
        headers={"Content-Disposition":f"attachment;filename=leaps_{datetime.today().strftime('%Y%m%d')}.csv"})

@app.route("/api/export/excel")
def export_excel():
    with _lock: rows=list(_state["results"])
    if not rows: return jsonify({"error":"No results"}),400
    wb=Workbook(); ws=wb.active; ws.title="LEAPS Results"; ws.sheet_view.showGridLines=False
    thin=Side(style="thin",color="1E2D45"); bdr=Border(left=thin,right=thin,top=thin,bottom=thin)
    ctr=Alignment(horizontal="center",vertical="center"); lft=Alignment(horizontal="left",vertical="center")
    def fill(h): return PatternFill("solid",fgColor=h)
    def fnt(bold=False,color="E2E8F0",size=10): return Font(bold=bold,color=color,name="Consolas",size=size)
    RS={"STRONG BUY":("003322","34D399"),"BUY":("1A2600","FBBF24"),"HOLD":("2A1800","FB923C"),"AVOID":("2A0000","F87171")}
    def sf(v):
        try: v=float(v); return fill("003322") if v>=8 else fill("1A2600") if v>=6 else fill("2A1000") if v>=4 else fill("2A0000")
        except: return fill("0D1220")
    COLS=[("#",4),("Ticker",9),("Name",24),("Sector",16),("Rating",14),("Score",8),
          ("IVR%",8),("IV Sc",7),("Liq",7),("Trend",7),("Conv",7),
          ("Price",10),("Expiry",14),("Days",7),("Strike",10),("B/E",10),("B/E%",8),
          ("Bid",8),("Ask",8),("Premium",10),("$/Ctr",13),
          ("IV%",8),("Delta",8),("Gamma",8),("Theta/d",9),("Vega",8),("Rho",8),
          ("Volume",9),("OI",9),("Spread%",9),
          ("Tgt",10),("Stk%",9),("LEAPS%",10),("Leverage",10),("Rec",10)]
    FM={"Ticker":"ticker","Name":"name","Sector":"sector","Rating":"rating","Score":"score",
        "IVR%":"ivr","IV Sc":"iv_score","Liq":"liq_score","Trend":"trend_score","Conv":"conv_score",
        "Price":"price","Expiry":"expiry","Days":"days","Strike":"strike","B/E":"be_price","B/E%":"be_pct",
        "Bid":"bid","Ask":"ask","Premium":"premium","$/Ctr":"cost",
        "IV%":"iv","Delta":"delta","Gamma":"gamma","Theta/d":"theta","Vega":"vega","Rho":"rho",
        "Volume":"volume","OI":"oi","Spread%":"spread","Tgt":"analyst_tgt",
        "Stk%":"stock_return","LEAPS%":"leaps_return","Leverage":"leverage_mult","Rec":"rec"}
    ws.merge_cells(f"A1:{get_column_letter(len(COLS))}1")
    c=ws["A1"]; c.value=f"  LEAPS SCANNER PRO  |  {datetime.today().strftime('%B %d, %Y')}  |  {len(rows)} results"
    c.fill=fill("080C14"); c.font=Font(bold=True,color="38BDF8",name="Consolas",size=12); c.alignment=lft; ws.row_dimensions[1].height=26
    for ci,(nm,wd) in enumerate(COLS,1):
        cl=ws.cell(row=2,column=ci,value=nm); cl.fill=fill("161F30")
        cl.font=Font(bold=True,color="38BDF8",name="Consolas",size=10); cl.alignment=ctr; cl.border=bdr
        ws.column_dimensions[get_column_letter(ci)].width=wd
    ws.row_dimensions[2].height=18; ws.freeze_panes="C3"
    for ri,row in enumerate(rows,3):
        bg="0D1220" if ri%2==0 else "111828"; ws.row_dimensions[ri].height=17
        c=ws.cell(row=ri,column=1,value=ri-2); c.fill=fill(bg); c.font=fnt(color="475569"); c.alignment=ctr; c.border=bdr
        for ci,(lbl,_) in enumerate(COLS[1:],2):
            fld=FM.get(lbl); val=row.get(fld,"") if fld else ""
            cl=ws.cell(row=ri,column=ci,value=val); cl.border=bdr; cl.alignment=ctr
            if lbl=="Rating":
                b2,fg=RS.get(str(val),("111111","888888")); cl.fill=fill(b2); cl.font=Font(bold=True,color=fg,name="Consolas",size=10)
            elif lbl in ("Score","IV Sc","Liq","Trend","Conv"): cl.fill=sf(val); cl.font=fnt(True,"E2E8F0")
            elif lbl in ("Price","Strike","B/E"): cl.fill=fill(bg); cl.font=Font(bold=True,color="38BDF8",name="Consolas",size=10)
            elif lbl in ("Premium","$/Ctr"): cl.fill=fill(bg); cl.font=Font(bold=True,color="FBBF24",name="Consolas",size=10)
            else: cl.fill=fill(bg); cl.font=fnt()
    buf=BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True,download_name=f"leaps_{datetime.today().strftime('%Y%m%d')}.xlsx")

# ═══════════════════════════════════════════════════════════════════
# EARNINGS
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/earnings/<ticker>')
def api_earnings(ticker):
    earn_date, earn_near = _get_earnings(ticker.upper())
    if earn_date:
        days_to = (datetime.strptime(earn_date,'%Y-%m-%d')-datetime.today()).days
        return jsonify({'ok':True,'ticker':ticker.upper(),'earn_date':earn_date,'days_to':days_to,'near':earn_near})
    return jsonify({'ok':False,'ticker':ticker.upper()})

# ═══════════════════════════════════════════════════════════════════
# SETTINGS
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/settings', methods=['GET'])
def settings_get():
    d = _load(); s = d.get('settings',{})
    safe = {k:v for k,v in s.items() if k!='smtp_pass'}
    safe['smtp_pass_set'] = bool(s.get('smtp_pass',''))
    return jsonify(safe)

@app.route('/api/settings', methods=['POST'])
def settings_save():
    b = request.get_json(silent=True) or {}
    d = _load()
    s = d.setdefault('settings',{})
    for k in ['email_to','smtp_host','smtp_port','smtp_user']:
        if k in b: s[k] = b[k]
    if b.get('smtp_pass'): s['smtp_pass'] = b['smtp_pass']
    _save(d)
    return jsonify({'status':'saved'})

@app.route('/api/settings/test_email', methods=['POST'])
def test_email():
    d = _load(); s = d.get('settings',{})
    to = s.get('email_to','')
    if not to: return jsonify({'ok':False,'error':'No email address saved'}), 400
    html = '<html><body style="background:#080c14;color:#e2e8f0;padding:24px;font-family:sans-serif"><h2 style="color:#38bdf8">LEAPS Scanner Test Email</h2><p>Your email alerts are working correctly!</p></body></html>'
    ok, err = _send_email(to, 'LEAPS Scanner — Test Email', html, s)
    return jsonify({'ok':ok,'error':err})

# ═══════════════════════════════════════════════════════════════════
# SAVED SCANS + ALERTS
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/saved_scans', methods=['GET'])
def saved_scans_get():
    return jsonify(_load().get('saved_scans',[]))

@app.route('/api/saved_scans/save', methods=['POST'])
def saved_scans_save():
    b = request.get_json(silent=True) or {}
    if not b.get('name'): return jsonify({'error':'Name required'}), 400
    d = _load()
    entry = {
        'id':       str(uuid.uuid4())[:8],
        'name':     b.get('name',''),
        'mode':     b.get('mode','sp500'),
        'custom_tickers': b.get('custom_tickers',''),
        'filters':  b.get('filters',{}),
        'schedule': b.get('schedule','none'),
        'created':  datetime.today().strftime('%Y-%m-%d'),
        'last_run': None,
        'last_count': None,
    }
    d.setdefault('saved_scans',[]).append(entry)
    _save(d)
    _register_scan_schedule(entry)
    return jsonify({'status':'saved','entry':entry})

@app.route('/api/saved_scans/remove', methods=['POST'])
def saved_scans_remove():
    b = request.get_json(silent=True) or {}
    sid = b.get('id','')
    if _scheduler:
        try: _scheduler.remove_job('scan_'+sid)
        except Exception: pass
    d = _load()
    d['saved_scans'] = [s for s in d.get('saved_scans',[]) if s.get('id')!=sid]
    _save(d)
    return jsonify({'status':'removed'})

@app.route('/api/saved_scans/run_now', methods=['POST'])
def saved_scans_run_now():
    b = request.get_json(silent=True) or {}
    sid = b.get('id','')
    threading.Thread(target=_scheduled_scan, args=(sid,), daemon=True).start()
    return jsonify({'status':'started'})

# ═══════════════════════════════════════════════════════════════════
# SECTOR HEATMAP
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/heatmap')
def api_heatmap():
    with _lock: results = list(_state.get('results',[]))
    if not results: return jsonify({'error':'Run a scan first'}), 400
    sectors = {}
    for r in results:
        sec = r.get('sector','Unknown')
        if sec not in sectors: sectors[sec] = []
        sectors[sec].append(r)
    hmap = []
    for sec, stocks in sorted(sectors.items()):
        scores  = [s['score'] for s in stocks]
        ivrs    = [s['ivr'] for s in stocks if s.get('ivr') is not None]
        best    = max(stocks, key=lambda x: x['score'])
        sb_cnt  = sum(1 for s in stocks if s['rating']=='STRONG BUY')
        buy_cnt = sum(1 for s in stocks if s['rating']=='BUY')
        hmap.append({
            'sector':    sec,
            'count':     len(stocks),
            'avg_score': round(sum(scores)/len(scores),1),
            'best_score':max(scores),
            'avg_ivr':   round(sum(ivrs)/len(ivrs),1) if ivrs else None,
            'strong_buys': sb_cnt,
            'buys':      buy_cnt,
            'best_ticker':best['ticker'],
            'best_name': best['name'],
            'best_rating':best['rating'],
            'stocks':    sorted(stocks, key=lambda x: x['score'], reverse=True)[:5],
        })
    hmap.sort(key=lambda x: x['avg_score'], reverse=True)
    return jsonify(hmap)

# ═══════════════════════════════════════════════════════════════════
# COMPARISON TOOL
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/compare', methods=['POST'])
def api_compare():
    b = request.get_json(silent=True) or {}
    tickers = [t.strip().upper() for t in b.get('tickers',[])]
    if not tickers: return jsonify({'error':'No tickers provided'}), 400
    tickers = tickers[:4]  # max 4
    # First check scan cache
    with _lock: cached = {r['ticker']:r for r in _state.get('results',[])}
    filt = {'max_iv':50,'min_delta':0.5,'min_days':180,'max_days':900,'min_oi':0}
    results = []
    for t in tickers:
        if t in cached:
            results.append(cached[t])
        else:
            r,_ = fetch_leaps(t, filt)
            if r: results.append(r)
    return jsonify(results)

# ═══════════════════════════════════════════════════════════════════
# POSITION SIZING — KELLY CRITERION
# ═══════════════════════════════════════════════════════════════════
@app.route('/api/position_size', methods=['POST'])
def position_size():
    b = request.get_json(silent=True) or {}
    try:
        account  = float(b.get('account_size', 10000))
        premium  = float(b.get('premium', 20))       # per share
        win_prob = float(b.get('win_prob', 0.55))    # estimated % chance of profit
        avg_win  = float(b.get('avg_win', 0.80))     # avg win as multiple of premium
        avg_loss = float(b.get('avg_loss', 1.0))     # avg loss as multiple of premium (usually 1.0 = total loss)
        max_risk_pct = float(b.get('max_risk_pct', 5.0)) / 100  # max % of account to risk

        # Kelly Criterion: f = (bp - q) / b
        # where b = avg_win/avg_loss (payoff ratio), p = win_prob, q = 1-p
        p = win_prob
        q = 1 - p
        b_ratio = avg_win / avg_loss if avg_loss > 0 else avg_win
        kelly_pct = (b_ratio * p - q) / b_ratio if b_ratio > 0 else 0
        kelly_pct = max(0, kelly_pct)  # floor at 0

        # Half-Kelly (more conservative, recommended)
        half_kelly = kelly_pct / 2

        # Cap at max_risk_pct
        safe_pct = min(half_kelly, max_risk_pct)

        # Dollar amounts
        kelly_dollars    = round(account * kelly_pct, 2)
        half_kelly_dollars = round(account * half_kelly, 2)
        safe_dollars     = round(account * safe_pct, 2)

        # Contract count (each contract = 100 shares)
        cost_per_contract = premium * 100
        contracts_kelly     = max(0, int(kelly_dollars / cost_per_contract)) if cost_per_contract>0 else 0
        contracts_half      = max(0, int(half_kelly_dollars / cost_per_contract)) if cost_per_contract>0 else 0
        contracts_safe      = max(0, int(safe_dollars / cost_per_contract)) if cost_per_contract>0 else 0

        # Expected value per contract
        ev = (p * avg_win * premium * 100) - (q * avg_loss * premium * 100)

        # Risk of ruin (simplified: chance of losing max_risk_pct or more)
        # R = (q/p)^(account*max_risk_pct/cost_per_contract) approximation
        try:
            ror = (q/p) ** contracts_safe if p > q and contracts_safe > 0 else (0 if p > q else 1)
        except Exception:
            ror = None

        return jsonify({
            'kelly_pct':     round(kelly_pct*100, 2),
            'half_kelly_pct': round(half_kelly*100, 2),
            'safe_pct':      round(safe_pct*100, 2),
            'kelly_dollars':    kelly_dollars,
            'half_kelly_dollars': half_kelly_dollars,
            'safe_dollars':     safe_dollars,
            'cost_per_contract': round(cost_per_contract, 2),
            'contracts_full_kelly': contracts_kelly,
            'contracts_half_kelly': contracts_half,
            'contracts_safe':       contracts_safe,
            'expected_value':       round(ev, 2),
            'risk_of_ruin':         round(ror*100,2) if ror is not None else None,
            'b_ratio':   round(b_ratio, 2),
            'edge':      round((p*avg_win - q*avg_loss)*100, 2),
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 400

if __name__=="__main__":
    port = int(os.environ.get("PORT", 5000))
    print(f"\n  LEAPS Scanner Pro  -  http://0.0.0.0:{port}\n")
    app.run(host="0.0.0.0", port=port, debug=False, threaded=True)
