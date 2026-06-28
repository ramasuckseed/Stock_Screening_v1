#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SCREENER SAHAM — Yahoo Finance  (Value + Trading)
=================================================
Menarik data fundamental & harga dari Yahoo Finance, menghitung indikator
teknikal (MA50, RSI-14, Stochastic %K-14), lalu menerapkan model skoring
Anda dan mengekspor hasil ke Excel berformat yang sama dengan Dashboard.

CARA PAKAI
----------
1. Install sekali:   pip install yfinance pandas openpyxl
2. Jalankan:
     python screener_yahoo.py                          # pakai daftar default (IDX)
     python screener_yahoo.py BBCA BBRI TLKM ASII       # ketik ticker langsung
     python screener_yahoo.py --file tickers.txt        # 1 ticker per baris
     python screener_yahoo.py BBCA TLKM --suffix .JK    # bursa lain: pakai suffix sesuai Yahoo
3. Output: Hasil_Screening_YYYY-MM-DD.xlsx  (siap dibuka / di-paste ke Stock Cockpit)

CATATAN
-------
- Ticker IDX di Yahoo memakai akhiran ".JK" (otomatis ditambahkan jika belum ada).
- "PER Industri" = MEDIAN PER per sektor di antara saham yang Anda screening
  (proksi peer; ganti manual bila punya angka industri resmi).
- Ini alat bantu penilaian, BUKAN rekomendasi investasi.
"""

import sys, argparse, datetime as dt
import pandas as pd
import numpy as np

# ----------------- PENGATURAN / THRESHOLD (samakan dgn sheet Pengaturan) -----------------
CFG = {
    "ROE_MIN": 0.15,
    "RSI_OVERSOLD": 30,
    "RSI_OVERBOUGHT": 70,
    "STOCH_OVERSOLD": 20,
    "STOCH_OVERBOUGHT": 80,
    "PBV_MAX": 3.0,
    "DIVYIELD_MIN": 0.02,
    "EPS_GROWTH_MIN": 0.0,
    "MIN_VALUE_TRX": 1_000_000_000,   # filter likuiditas: Volume x Harga (Rp)
}

DEFAULT_TICKERS = ["BBCA","BBRI","BMRI","TLKM","ASII","UNVR","ICBP","KLBF",
                   "ANTM","ADRO","INDF","PGAS","SMGR","JPFA","MDKA"]

# ----------------- INDIKATOR TEKNIKAL -----------------
def rsi(series: pd.Series, period: int = 14) -> float:
    """RSI metode Wilder."""
    delta = series.diff()
    gain = delta.clip(lower=0)
    loss = -delta.clip(upper=0)
    avg_gain = gain.ewm(alpha=1/period, min_periods=period, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1/period, min_periods=period, adjust=False).mean()
    rs = avg_gain / avg_loss.replace(0, np.nan)
    out = 100 - (100 / (1 + rs))
    out = out.where(avg_loss != 0, 100.0)          # semua naik -> RSI 100
    return float(out.iloc[-1]) if len(out.dropna()) else np.nan

def stochastic_k(high, low, close, period: int = 14) -> float:
    """Stochastic %K (fast)."""
    ll = low.rolling(period).min()
    hh = high.rolling(period).max()
    denom = (hh - ll).replace(0, np.nan)
    k = 100 * (close - ll) / denom
    return float(k.iloc[-1]) if len(k.dropna()) else np.nan

def ma(series: pd.Series, period: int = 50) -> float:
    m = series.rolling(period).mean()
    return float(m.iloc[-1]) if len(m.dropna()) else np.nan

# ----------------- AMBIL DATA SATU SAHAM -----------------
def fetch_one(ticker: str) -> dict:
    import yfinance as yf
    t = yf.Ticker(ticker)
    info = {}
    try:
        info = t.info or {}
    except Exception:
        info = {}

    hist = t.history(period="6mo", interval="1d", auto_adjust=False)
    if hist is None or hist.empty:
        raise ValueError("riwayat harga kosong")

    close = hist["Close"].dropna()
    high, low = hist["High"], hist["Low"]
    last = float(close.iloc[-1])
    prev = float(close.iloc[-2]) if len(close) > 1 else last
    chg = (last - prev) / prev if prev else np.nan
    vol = float(hist["Volume"].iloc[-1]) if "Volume" in hist else np.nan

    # fundamental (beberapa field bisa tidak tersedia -> NaN)
    def g(*keys):
        for k in keys:
            v = info.get(k)
            if v is not None and v == v:
                return float(v)
        return np.nan

    per = g("trailingPE")
    pbv = g("priceToBook")
    roe = g("returnOnEquity")
    div = g("dividendYield")
    if div == div and div > 1:      # kadang Yahoo kirim dlm persen (4.5), normalkan
        div = div / 100.0
    eps_gr = g("earningsGrowth", "earningsQuarterlyGrowth")

    # Price to Cash Flow = Market Cap / Operating Cash Flow
    mcap = g("marketCap")
    ocf = g("operatingCashflow")
    pcf = mcap / ocf if (mcap == mcap and ocf == ocf and ocf) else np.nan

    return {
        "Kode": ticker.replace(".JK", ""),
        "Nama": info.get("shortName") or info.get("longName") or ticker,
        "Sektor": info.get("sector") or info.get("industry") or "-",
        "Harga": last, "Chg %": chg, "Volume": vol,
        "PER": per, "PBV": pbv, "P/CF": pcf,
        "ROE": roe, "Div Yield": div, "EPS Gr.": eps_gr,
        "MA50": ma(close, 50), "RSI(14)": rsi(close, 14),
        "Stoch %K": stochastic_k(high, low, close, 14),
    }

# ----------------- SKORING -----------------
def score_rows(df: pd.DataFrame) -> pd.DataFrame:
    # PER industri = median per sektor (proksi peer)
    med = df.groupby("Sektor")["PER"].transform(lambda s: s[s > 0].median())
    df["PER Industri"] = med.fillna(df.loc[df["PER"] > 0, "PER"].median())

    def s(row):
        c_roe  = 1 if row["ROE"]   > CFG["ROE_MIN"]            else 0
        c_per  = 1 if (row["PER"] > 0 and row["PER Industri"] > 0 and row["PER"] < row["PER Industri"]) else 0
        c_eps  = 1 if row["EPS Gr."] > CFG["EPS_GROWTH_MIN"]   else 0
        c_ma   = 1 if row["Harga"] > row["MA50"]               else 0
        c_rsi  = 1 if row["RSI(14)"] < CFG["RSI_OVERSOLD"]     else 0
        skor   = c_roe + c_per + c_eps + c_ma + c_rsi          # Model Anda (maks 5)

        c_pbv  = 1 if (0 < row["PBV"] < CFG["PBV_MAX"])        else 0
        c_div  = 1 if row["Div Yield"] >= CFG["DIVYIELD_MIN"]  else 0
        skor_value  = c_roe + c_per + c_eps + c_pbv + c_div    # maks 5
        c_stoch = 1 if row["Stoch %K"] < CFG["STOCH_OVERSOLD"] else 0
        skor_timing = c_ma + c_rsi + c_stoch                  # maks 3

        sinyal = {5:"Strong Buy",4:"Buy",3:"Hold",2:"Reduce",1:"Sell",0:"Hindari"}[int(skor)]

        notes = []
        if row["RSI(14)"] > CFG["RSI_OVERBOUGHT"]: notes.append("RSI jenuh beli")
        if row["Stoch %K"] > CFG["STOCH_OVERBOUGHT"]: notes.append("Stoch jenuh beli")
        if (row["Volume"]*row["Harga"]) < CFG["MIN_VALUE_TRX"]: notes.append("Likuiditas tipis")
        return pd.Series({"SKOR":skor,"SINYAL":sinyal,"Skor Value":skor_value,
                          "Skor Timing":skor_timing,"Catatan":" | ".join(notes)})

    return df.join(df.apply(s, axis=1))

# ----------------- EKSPOR EXCEL -----------------
def export_excel(df: pd.DataFrame, path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

    NAVY,GOLD,WHITE = "1F2D3D","C9A227","FFFFFF"
    thin = Side(style="thin", color="B0B0B0"); bd = Border(thin,thin,thin,thin)
    ctr = Alignment(horizontal="center", vertical="center", wrap_text=True)

    order = ["Kode","Nama","Sektor","Harga","Chg %","Volume","PER","PER Industri",
             "PBV","P/CF","ROE","Div Yield","EPS Gr.","MA50","RSI(14)","Stoch %K",
             "SKOR","SINYAL","Skor Value","Skor Timing","Catatan"]
    df = df[order]

    wb = Workbook(); ws = wb.active; ws.title = "Hasil Screening"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "HASIL SCREENING — " + dt.date.today().isoformat()
    ws["A1"].font = Font(name="Arial", bold=True, color=NAVY, size=14)
    ws["A2"] = "Sumber: Yahoo Finance | Model skoring pribadi, bukan rekomendasi investasi"
    ws["A2"].font = Font(name="Arial", italic=True, color="666666", size=9)

    HR = 4
    for j,name in enumerate(order, start=1):
        c = ws.cell(row=HR, column=j, value=name)
        c.font = Font(name="Arial", bold=True, color=WHITE); c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = ctr; c.border = bd
    pct = {"Chg %","ROE","Div Yield","EPS Gr."}
    num0 = {"Harga","Volume","MA50","PER Industri"}
    for i,(_,row) in enumerate(df.iterrows(), start=HR+1):
        for j,name in enumerate(order, start=1):
            v = row[name]
            if isinstance(v,float) and (v!=v): v = None     # NaN -> kosong
            c = ws.cell(row=i, column=j, value=v); c.border = bd
            c.font = Font(name="Arial", size=10)
            if name in pct: c.number_format = "0.0%"
            elif name in num0: c.number_format = "#,##0"
            elif name in {"PER","PBV","P/CF"}: c.number_format = "0.0"
            elif name in {"RSI(14)","Stoch %K"}: c.number_format = "0"
            if name in {"Kode","SKOR","SINYAL","Skor Value","Skor Timing"}: c.alignment = ctr

    widths = [9,20,16,11,9,13,8,11,8,8,9,9,9,10,8,9,7,12,9,9,26]
    for j,w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"
    last = HR + len(df)
    cS = get_column_letter(order.index("SKOR")+1)
    cG = get_column_letter(order.index("SINYAL")+1)
    ws.conditional_formatting.add(f"{cS}{HR+1}:{cS}{last}",
        ColorScaleRule(start_type='num',start_value=0,start_color='C00000',
                       mid_type='num',mid_value=3,mid_color='FFC000',
                       end_type='num',end_value=5,end_color='00B050'))
    for txt,col in {"Strong Buy":"00B050","Buy":"92D050","Hold":"FFC000",
                    "Reduce":"ED7D31","Sell":"C00000","Hindari":"7F1A1A"}.items():
        ws.conditional_formatting.add(f"{cG}{HR+1}:{cG}{last}",
            CellIsRule(operator='equal', formula=[f'"{txt}"'],
                       fill=PatternFill('solid',fgColor=col),
                       font=Font(name="Arial",bold=True,color="FFFFFF")))
    wb.save(path)

# ----------------- MAIN -----------------
def main():
    ap = argparse.ArgumentParser(description="Screener saham via Yahoo Finance")
    ap.add_argument("tickers", nargs="*", help="kode saham, mis. BBCA BBRI TLKM")
    ap.add_argument("--file", help="file teks, 1 ticker per baris")
    ap.add_argument("--suffix", default=".JK", help="akhiran bursa Yahoo (default .JK / IDX)")
    ap.add_argument("--out", default=None, help="nama file output xlsx")
    args = ap.parse_args()

    tickers = args.tickers
    if args.file:
        with open(args.file) as f:
            tickers += [ln.strip() for ln in f if ln.strip() and not ln.startswith("#")]
    if not tickers:
        tickers = DEFAULT_TICKERS
    tickers = [t if t.upper().endswith(args.suffix.upper()) else t.upper()+args.suffix for t in tickers]

    rows, fails = [], []
    for tk in tickers:
        try:
            print(f"  · ambil {tk} ...", flush=True)
            rows.append(fetch_one(tk))
        except Exception as e:
            fails.append((tk, str(e)))
            print(f"    ! gagal {tk}: {e}")
    if not rows:
        print("Tidak ada data berhasil diambil. Cek koneksi / ticker."); sys.exit(1)

    df = score_rows(pd.DataFrame(rows))
    df = df.sort_values("SKOR", ascending=False).reset_index(drop=True)

    show = df[["Kode","Harga","PER","ROE","RSI(14)","Stoch %K","SKOR","SINYAL"]].copy()
    pd.set_option("display.width", 120)
    print("\n=== RINGKASAN (urut skor) ===")
    print(show.to_string(index=False))

    out = args.out or f"Hasil_Screening_{dt.date.today().isoformat()}.xlsx"
    export_excel(df, out)
    print(f"\nTersimpan: {out}")
    if fails:
        print("Gagal:", ", ".join(t for t,_ in fails))

if __name__ == "__main__":
    main()
