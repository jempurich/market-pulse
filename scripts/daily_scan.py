#!/usr/bin/env python3
"""
Daily US Market Pulse Scanner (No Paid API Required)
- Fetches TraderMonty Market Breadth CSV & Uptrend Ratio CSV (11 Sectors)
- Scans 40+ leading US stocks with yfinance using Minervini Trend Template
- Outputs structured JSON to data/latest.json
"""

from __future__ import annotations

import io
import json
from datetime import datetime, timezone
from pathlib import Path

import numpy as np
import pandas as pd
import requests
import yfinance as yf

BREADTH_CSV_URL = "https://tradermonty.github.io/market-breadth-analysis/market_breadth_data.csv"
UPTREND_SECTOR_URL = "https://raw.githubusercontent.com/tradermonty/uptrend-dashboard/main/data/sector_summary.csv"
UPTREND_TS_URL = "https://raw.githubusercontent.com/tradermonty/uptrend-dashboard/main/data/uptrend_ratio_timeseries.csv"

SECTOR_GROUPS = {
    "Technology": "Cyclical",
    "Consumer Cyclical": "Cyclical",
    "Communication Services": "Cyclical",
    "Financial": "Cyclical",
    "Industrials": "Cyclical",
    "Healthcare": "Defensive",
    "Consumer Defensive": "Defensive",
    "Utilities": "Defensive",
    "Real Estate": "Defensive",
    "Energy": "Commodity",
    "Basic Materials": "Commodity",
}

UNIVERSE = {
    # Biotech & Healthcare
    "REGN": "Healthcare", "AMGN": "Healthcare", "GILD": "Healthcare", "BIIB": "Healthcare",
    "VRTX": "Healthcare", "MRNA": "Healthcare", "LLY": "Healthcare", "ABBV": "Healthcare",
    "TMO": "Healthcare", "ISRG": "Healthcare", "UNH": "Healthcare", "ALNY": "Healthcare",
    # Industrials
    "UPS": "Industrials", "CAT": "Industrials", "HON": "Industrials", "GE": "Industrials",
    "RTX": "Industrials", "ETN": "Industrials", "PWR": "Industrials", "URI": "Industrials",
    # Technology & Semis
    "NVDA": "Technology", "AVGO": "Technology", "MSFT": "Technology", "AAPL": "Technology",
    "AMD": "Technology", "CRWD": "Technology", "PLTR": "Technology", "META": "Communication Services",
    "GOOGL": "Communication Services", "NFLX": "Communication Services",
    # Consumer & Defensive
    "AMZN": "Consumer Cyclical", "TSLA": "Consumer Cyclical", "HD": "Consumer Cyclical",
    "MCD": "Consumer Cyclical", "COST": "Consumer Defensive", "WMT": "Consumer Defensive",
    # Energy & Financials
    "XOM": "Energy", "CVX": "Energy", "JPM": "Financial", "GS": "Financial",
}


def fetch_csv(url: str) -> pd.DataFrame:
    resp = requests.get(url, timeout=30)
    resp.raise_for_status()
    return pd.read_csv(io.StringIO(resp.text))


def analyze_breadth() -> dict:
    df = fetch_csv(BREADTH_CSV_URL)
    date_col = next((c for c in df.columns if "date" in c.lower()), df.columns[0])
    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df = df.dropna(subset=[date_col]).sort_values(date_col).reset_index(drop=True)

    ma8_col = next((c for c in df.columns if "8ma" in c.lower() or "short" in c.lower()), None)
    ma200_col = next((c for c in df.columns if "200ma" in c.lower() or "long" in c.lower()), None)

    latest = df.iloc[-1]
    latest_date = str(latest[date_col].date())
    ma8 = float(latest[ma8_col]) if ma8_col and pd.notna(latest[ma8_col]) else 0.5
    ma200 = float(latest[ma200_col]) if ma200_col and pd.notna(latest[ma200_col]) else 0.5
    ma8_5d = float(df.iloc[-6][ma8_col]) if ma8_col and len(df) > 6 and pd.notna(df.iloc[-6][ma8_col]) else ma8
    ma200_20d = float(df.iloc[-21][ma200_col]) if ma200_col and len(df) > 21 and pd.notna(df.iloc[-21][ma200_col]) else ma200

    ma8_rising = ma8 > ma8_5d
    ma200_uptrend = ma200 > ma200_20d
    gap = ma8 - ma200
    pct_rank = float((df[ma8_col].dropna() < ma8).mean() * 100) if ma8_col else 50.0

    # Composite breadth score (0-100)
    score = 50.0
    if ma8 >= 0.60:
        score += 15
    elif ma8 < 0.40:
        score -= 20
    if ma200_uptrend:
        score += 12
    else:
        score -= 10
    if gap > 0.02:
        score += 10
    elif gap < -0.02:
        score -= 12
    if ma8_rising:
        score += 6
    else:
        score -= 6
    score += (pct_rank - 50) * 0.2
    score = max(0.0, min(100.0, round(score, 1)))

    return {
        "latest_date": latest_date,
        "score": score,
        "ma8": round(ma8, 4),
        "ma200": round(ma200, 4),
        "gap": round(gap, 4),
        "ma8_rising": ma8_rising,
        "ma200_uptrend": ma200_uptrend,
        "percentile": round(pct_rank, 1),
    }


SEC_WORKSHEET_MAP = {
    "sec_healthcare": "Healthcare",
    "sec_technology": "Technology",
    "sec_consumerdefensive": "Consumer Defensive",
    "sec_communicationservices": "Communication Services",
    "sec_industrials": "Industrials",
    "sec_consumercyclical": "Consumer Cyclical",
    "sec_realestate": "Real Estate",
    "sec_energy": "Energy",
    "sec_basicmaterials": "Basic Materials",
    "sec_financial": "Financial",
    "sec_utilities": "Utilities",
}


def analyze_uptrend() -> dict:
    ts = fetch_csv(UPTREND_TS_URL)
    ts["date"] = pd.to_datetime(ts["date"], errors="coerce")
    all_df = ts[ts["worksheet"].str.lower() == "all"].dropna(subset=["date"]).sort_values("date")
    latest_all = all_df.iloc[-1]
    latest_date = str(latest_all["date"].date())
    overall_ratio = round(float(latest_all["ratio"]) * 100, 1)
    overall_trend = str(latest_all.get("trend", "up")).lower()

    sectors = []
    for ws, grp in ts[ts["worksheet"].str.lower().isin(SEC_WORKSHEET_MAP.keys())].groupby("worksheet"):
        g = grp.dropna(subset=["date"]).sort_values("date")
        if g.empty:
            continue
        last = g.iloc[-1]
        ratio = round(float(last["ratio"]) * 100, 1)
        slope = float(last["slope"]) if pd.notna(last.get("slope")) else 0.0
        trend = str(last.get("trend", "up")).lower()
        name = SEC_WORKSHEET_MAP[str(ws).strip().lower()]
        # Normalize sector naming
        cat = "normal"
        badge = "ปกติ (Up)" if trend == "up" else "อ่อนตัว"
        if trend == "down":
            cat = "warn"
            badge = "ขาลง (หลีกเลี่ยง)"
        elif ratio < 9.7 and trend == "up":
            cat = "rebound"
            badge = "Oversold / หันขึ้น"
        elif ratio >= 19.0 and trend == "up":
            cat = "lead"
            badge = "กลุ่มนำตลาด"
        sectors.append({
            "name": name,
            "group": SECTOR_GROUPS.get(name, "Other"),
            "ratio": ratio,
            "trend": "Up" if trend == "up" else "Down",
            "slope": f"{slope:+.4f}",
            "cat": cat,
            "badge": badge,
        })

    sectors.sort(key=lambda x: x["ratio"], reverse=True)
    if sectors and sectors[0]["cat"] == "lead":
        sectors[0]["badge"] = "นำตลาด #1"

    up_count = sum(1 for s in sectors if s["trend"] == "Up")
    total_sectors = max(1, len(sectors))

    # Composite uptrend score
    score = 20.0
    score += min(35.0, overall_ratio * 1.1)
    score += (up_count / total_sectors) * 30.0
    if overall_trend == "up":
        score += 10.0
    score = max(0.0, min(100.0, round(score, 1)))

    return {
        "latest_date": latest_date,
        "score": score,
        "overall_ratio": overall_ratio,
        "overall_trend": overall_trend,
        "uptrend_sectors": up_count,
        "total_sectors": total_sectors,
        "sectors": sectors,
    }


def scan_stocks(leading_sectors: set[str]) -> tuple[dict, list[dict]]:
    tickers = list(UNIVERSE.keys()) + ["SPY"]
    data = yf.download(tickers, period="1y", group_by="ticker", auto_adjust=True, progress=False)

    spy_close = data["SPY"]["Close"].dropna()
    spy_1w = round(float((spy_close.iloc[-1] / spy_close.iloc[-6] - 1) * 100), 1)
    spy_1m = round(float((spy_close.iloc[-1] / spy_close.iloc[-22] - 1) * 100), 1)
    spy_3m = round(float((spy_close.iloc[-1] / spy_close.iloc[-64] - 1) * 100), 1)
    spy_meta = {
        "close": round(float(spy_close.iloc[-1]), 2),
        "ret_1w": spy_1w,
        "ret_1m": spy_1m,
        "ret_3m": spy_3m,
        "latest_date": str(spy_close.index[-1].date()),
    }

    picks = []
    for t, sector in UNIVERSE.items():
        try:
            df = data[t].dropna()
            if len(df) < 200:
                continue
            close = df["Close"]
            high = df["High"]
            low = df["Low"]
            vol = df["Volume"]

            px = float(close.iloc[-1])
            sma50 = float(close.rolling(50).mean().iloc[-1])
            sma200 = float(close.rolling(200).mean().iloc[-1])
            sma200_prev = float(close.rolling(200).mean().iloc[-21])

            hi52 = float(high.max())
            lo52 = float(low.min())
            dist_hi52 = (px / hi52 - 1) * 100
            dist_lo52 = (px / lo52 - 1) * 100

            ret_1w = (px / float(close.iloc[-6]) - 1) * 100
            ret_1m = (px / float(close.iloc[-22]) - 1) * 100
            ret_3m = (px / float(close.iloc[-64]) - 1) * 100

            tr = pd.concat([
                high - low,
                (high - close.shift(1)).abs(),
                (low - close.shift(1)).abs(),
            ], axis=1).max(axis=1)
            atr14 = float(tr.rolling(14).mean().iloc[-1])

            pivot_20d = float(high.iloc[-20:].max())
            dist_pivot = (px / pivot_20d - 1) * 100
            low_10d = float(low.iloc[-10:].min())

            raw_stop = low_10d * 0.995
            stop_pct = (1 - raw_stop / px) * 100
            if stop_pct < 3.0 or stop_pct > 8.5:
                raw_stop = px - 1.5 * atr14
                stop_pct = (1 - raw_stop / px) * 100

            score = 0
            if px > sma50: score += 15
            if px > sma200: score += 15
            if sma50 > sma200: score += 15
            if sma200 > sma200_prev: score += 10
            if dist_hi52 >= -15: score += 15
            if dist_lo52 >= 25: score += 10
            if ret_3m > spy_3m: score += 10
            if ret_1m > spy_1m: score += 5
            if -5 <= dist_pivot <= 0: score += 5

            vol_ratio = float(vol.iloc[-5:].mean() / vol.iloc[-50:].mean())
            in_lead_sector = sector in leading_sectors

            # Build readable Thai tag & note
            if dist_hi52 >= -1.5 and stop_pct <= 5.0:
                tag = f"จ่อเบรก {dist_hi52:.1f}%"
                note = "จ่อ 52W High และ Stop-loss แคบมาก"
            elif stop_pct <= 4.0:
                tag = f"Stop แคบ {stop_pct:.1f}%"
                note = "ทรงขาขึ้นชัดเจน คุมความเสี่ยงได้แคบ"
            elif ret_1w >= 10.0:
                tag = f"แรง 1W +{ret_1w:.0f}%"
                note = "โมเมนตัมแรงมาก อย่ารีบไล่ราคา รอย่อหรือเบรก"
            else:
                tag = f"ห่าง High {dist_hi52:.1f}%"
                note = "ขาขึ้นแข็งแรงกว่าตลาด พักตัวใกล้แนวต้าน"

            target_2r = round(pivot_20d + 2 * (pivot_20d - raw_stop), 2)
            target_3r = round(pivot_20d + 3 * (pivot_20d - raw_stop), 2)

            picks.append({
                "ticker": t,
                "sector": sector,
                "in_lead_sector": in_lead_sector,
                "score": score,
                "close": round(px, 2),
                "pivot": round(pivot_20d, 2),
                "dist_pivot": round(dist_pivot, 1),
                "dist_hi52": round(dist_hi52, 1),
                "stop": round(raw_stop, 2),
                "stop_pct": round(stop_pct, 1),
                "target_2r": target_2r,
                "target_3r": target_3r,
                "ret_1w": round(ret_1w, 1),
                "ret_1m": round(ret_1m, 1),
                "ret_3m": round(ret_3m, 1),
                "vol_ratio": round(vol_ratio, 2),
                "tag": tag,
                "note": note,
            })
        except Exception:
            continue

    # Prioritize: Score 100, tight stop (<=7%), leading sector, strong 3M return
    picks.sort(
        key=lambda x: (
            x["score"],
            1 if x["stop_pct"] <= 7.0 else 0,
            1 if x["in_lead_sector"] else 0,
            x["ret_3m"],
        ),
        reverse=True,
    )
    return spy_meta, picks[:10]


def determine_regime(breadth_score: float, uptrend_score: float) -> dict:
    avg = round((breadth_score + uptrend_score) / 2, 1)
    if avg >= 70:
        return {
            "zone": "BULLISH",
            "label": "BULLISH (ตลาดแข็งแรง)",
            "color": "green",
            "target_min_pct": 75,
            "target_max_pct": 100,
            "sizing_guidance": "เปิดไม้เต็มขนาดตามแผนได้ (เสี่ยง 0.75% ถึง 1.0% ต่อไม้)",
            "summary": "ตลาดอยู่ในขาขึ้นแข็งแรง แรงซื้อกระจายตัวดี สามารถถือหุ้นสัดส่วนสูงในกลุ่มนำตลาดได้",
        }
    elif avg >= 45:
        return {
            "zone": "NEUTRAL",
            "label": "NEUTRAL (ก้ำกึ่ง / กำลังลุ้นฟื้นตัว)",
            "color": "amber",
            "target_min_pct": 50,
            "target_max_pct": 75,
            "sizing_guidance": "ลดขนาดไม้ใหม่ลง 25% ถึง 50% (เสี่ยง 0.5% ต่อไม้) และคัดเฉพาะกลุ่มนำตลาด",
            "summary": "ตลาดยังไม่แข็งแรงเต็มที่แต่เริ่มเห็นสัญญาณฟื้นตัว เหมาะกับการถือหุ้นอย่างระมัดระวังและเน้นคัดตัวนำ",
        }
    else:
        return {
            "zone": "DEFENSIVE",
            "label": "DEFENSIVE (อ่อนแอ / เน้นถือเงินสด)",
            "color": "red",
            "target_min_pct": 0,
            "target_max_pct": 30,
            "sizing_guidance": "งดเปิดไม้ Swing ใหม่ เน้นถือเงินสดและปกป้องเงินต้นเป็นหลัก",
            "summary": "ตลาดอ่อนแอและมีความเสี่ยงสูง แนะนำลดสัดส่วนการถือหุ้นและรอจนความกว้างตลาดเริ่มฟื้นตัว",
        }


def main() -> None:
    breadth = analyze_breadth()
    uptrend = analyze_uptrend()
    lead_sectors = {s["name"] for s in uptrend["sectors"] if s["cat"] == "lead"}
    spy_meta, top_picks = scan_stocks(lead_sectors)
    regime = determine_regime(breadth["score"], uptrend["score"])

    payload = {
        "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "market_date": spy_meta["latest_date"],
        "regime": regime,
        "spy": spy_meta,
        "breadth": breadth,
        "uptrend": uptrend,
        "top_picks": top_picks,
    }

    out_path = Path(__file__).resolve().parent.parent / "data" / "latest.json"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Wrote {out_path} (date={payload['market_date']}, zone={regime['zone']}, picks={len(top_picks)})")


if __name__ == "__main__":
    main()
