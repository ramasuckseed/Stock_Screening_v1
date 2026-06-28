# Stock Cockpit + Screener Yahoo Finance

Dua berkas yang saling melengkapi:

| Berkas | Fungsi |
|---|---|
| **Stock_Cockpit.xlsx** | Dashboard + model sinyal + portfolio tracker + watchlist (manual / paste data). |
| **screener_yahoo.py** | Aplikasi penarik data otomatis dari Yahoo Finance → menghasilkan `Hasil_Screening_*.xlsx`. |
| **tickers.txt** | Contoh daftar saham untuk screener. |

## Alur kerja
1. `pip install yfinance pandas openpyxl` (sekali saja).
2. `python screener_yahoo.py --file tickers.txt`
3. Buka `Hasil_Screening_YYYY-MM-DD.xlsx`, salin baris yang menarik ke sheet **Dashboard** pada `Stock_Cockpit.xlsx` (kolom biru).
4. Catat posisi di sheet **Portfolio**, calon entry di **Watchlist**.
5. Atur semua ambang (ROE, RSI, Stochastic, PBV, lot) di sheet **Pengaturan** — skor menyesuaikan otomatis. Threshold yang sama ada di `CFG` dalam `screener_yahoo.py`.

## Model skoring (maks 5 — "Model Anda")
ROE > minimum · PER < PER industri · pertumbuhan laba > 0 · harga > MA50 · RSI < oversold
→ 5 Strong Buy · 4 Buy · 3 Hold · 2 Reduce · 1 Sell · 0 Hindari

Tambahan (improvement): **Skor Value** (fundamental) & **Skor Timing** (teknikal) dipisah,
plus kolom Catatan otomatis (jenuh beli / likuiditas tipis).

> Alat bantu penilaian pribadi, **bukan** rekomendasi investasi.
