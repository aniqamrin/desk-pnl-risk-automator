# Desk P&L & Risk Automator (Excel VBA + Python)

Daily FX and Rates trading-desk automation built with Excel VBA (`.bas` modules) and a zero-dependency Python engine. It takes raw trade blotters, mark-to-market FX rates, and book risk limits, checks for bad or duplicate trades, calculates P&L and risk exposure, and builds a ready-to-send workbook and summary.

## What It Automates

1. **Blotter Validation & Exception Logging**
   - Imports `data/sample_trades.csv`, `data/sample_fx_rates.csv`, and `data/risk_limits.csv`.
   - Catches duplicate `trade_id` rows, missing currency pairs, invalid sides (`BUY`/`SELL`), and non-positive notionals, writing them to `ExceptionsLog` instead of letting broken rows skew totals.
2. **Mark-to-Market P&L, Net Open Position & Risk Metrics**
   - **Signed Position (MYR):** `direction * notional_base * mtm_rate * to_myr_rate`
   - **MtM P&L (MYR):** `(mtm_rate - trade_rate) * notional_base * to_myr_rate` for `BUY` (reversed for `SELL`)
   - **+1% FX Stress Shock (MYR):** `signed_pos_myr * 0.01`
   - **1-Day 99% Parametric VaR (MYR):** `abs(signed_pos_myr) * daily_vol * 2.3263`
   - **Limit Status:** Flags each book as `OK`, `WARNING` (`>= 80%` utilization), or `BREACH` (`>= 100%` utilization or stop-loss hit).
3. **Excel Workbook + PDF / Summary Export**
   - In Excel, `vba/modBlotterImport.bas`, `vba/modPnLRiskCalc.bas`, and `vba/modReportExport.bas` populate live `INDEX/MATCH`, `SUMIFS`, and `IF` formulas, apply conditional status highlights, and export `DeskSummary` to landscape A4 PDF (`ExportAsFixedFormat`).
   - In Python, `python/run_daily.py` computes the same figures using `Decimal` arithmetic and writes `output/Desk_PnL_Risk_Pack.xlsx` (with live Excel formulas inside), `output/daily_desk_summary.md`, and `output/daily_desk_summary.csv`.

## Repository Layout

- `vba/modBlotterImport.bas`: CSV import and trade validation macro (`ImportDailyBlotterAndRates`)
- `vba/modPnLRiskCalc.bas`: Live formula injection, book aggregation, and limit formatting (`RecalculateDeskPnLAndRisk`)
- `vba/modReportExport.bas`: Master runner, landscape A4 PDF export, and optional Outlook draft (`RunDailyDeskPack`)
- `python/risk_engine.py`: `Decimal` P&L, NOP, VaR, stress shock, and limit-status calculator
- `python/xlsx_builder.py`: Pure-Python OOXML `.xlsx` builder with live formulas and styled cells
- `python/run_daily.py`: CLI runner generating the daily Excel workbook and Markdown/CSV summaries
- `tests/test_risk_engine.py`: Unit tests covering FX conversion, limit thresholds, exception handling, and `.xlsx` XML/formula validity
- `scripts/import_vba_to_xlsm.ps1`: Windows PowerShell helper to import `vba/*.bas` into a macro-enabled `.xlsm` workbook

## Quick Start

Requires Python 3.10+ (uses standard library only, no external packages).

```bash
# 1. Run unit tests
python -m unittest discover -s tests -v

# 2. Generate output/Desk_PnL_Risk_Pack.xlsx and daily summaries
python python/run_daily.py
```

To use the VBA macros inside Microsoft Excel on Windows:

1. Run `python python/run_daily.py` to generate `output/Desk_PnL_Risk_Pack.xlsx`.
2. Open the workbook in Excel, press `Alt + F11`, and import the three `.bas` files from `vba/` (or run `scripts/import_vba_to_xlsm.ps1` with VBA project access enabled).
3. Save as `.xlsm` and run `RunDailyDeskPack`.
