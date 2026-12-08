"""One-command daily trading desk P&L and risk pack runner."""

from __future__ import annotations

import csv
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from python.risk_engine import render_markdown_summary, run_risk_engine
from python.xlsx_builder import write_xlsx_workbook


def main() -> None:
    data_dir = ROOT / "data"
    out_dir = ROOT / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    result = run_risk_engine(
        trades_path=data_dir / "sample_trades.csv",
        rates_path=data_dir / "sample_fx_rates.csv",
        limits_path=data_dir / "risk_limits.csv",
    )

    xlsx_path = write_xlsx_workbook(result, out_dir / "Desk_PnL_Risk_Pack.xlsx")
    md_text = render_markdown_summary(result)
    (out_dir / "daily_desk_summary.md").write_text(md_text, encoding="utf-8")

    with (out_dir / "daily_desk_summary.csv").open("w", encoding="utf-8", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["book", "trade_count", "nop_myr", "nop_limit_myr", "nop_util_ratio", "mtm_pnl_myr", "stress_1pct_myr", "var_99_1d_myr", "status"])
        for s in result.book_summaries:
            writer.writerow([s.book, s.trade_count, s.nop_myr, s.nop_limit_myr, s.nop_util_ratio, s.mtm_pnl_myr, s.stress_1pct_myr, s.var_99_1d_myr, s.status])

    print(md_text)
    print(f"Workbook written: {xlsx_path}")


if __name__ == "__main__":
    main()
