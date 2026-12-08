import tempfile
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path
import xml.etree.ElementTree as ET

from python.risk_engine import (
    FxRate,
    RiskLimit,
    TradeInput,
    classify_book_status,
    evaluate_trade,
    run_risk_engine,
)
from python.xlsx_builder import write_xlsx_workbook

ROOT = Path(__file__).resolve().parent.parent


class TestRiskEngineAndWorkbook(unittest.TestCase):
    def test_buy_and_sell_mtm_pnl_and_myr_conversion(self) -> None:
        usdmyr = FxRate("USDMYR", Decimal("4.4380"), Decimal("0.0042"), Decimal("1.0"))
        buy_trade = TradeInput("T1", "2026-12-08", "FX_SPOT_KL", "USDMYR", "BUY", Decimal("1000000"), Decimal("4.4210"), "A.Azri")
        valued_buy = evaluate_trade(buy_trade, usdmyr)
        self.assertEqual(valued_buy.mtm_pnl_myr, Decimal("17000.00"))
        self.assertEqual(valued_buy.signed_pos_myr, Decimal("4438000.00"))

        eurusd = FxRate("EURUSD", Decimal("1.0585"), Decimal("0.0055"), Decimal("4.4380"))
        sell_trade = TradeInput("T2", "2026-12-08", "RATES_DESK", "EURUSD", "SELL", Decimal("500000"), Decimal("1.0600"), "D.Wong")
        valued_sell = evaluate_trade(sell_trade, eurusd)
        # (1.0600 - 1.0585) * 500000 * 4.4380 = 750 * 4.4380 = 3328.50 MYR
        self.assertEqual(valued_sell.mtm_pnl_myr, Decimal("3328.50"))
        self.assertEqual(valued_sell.signed_pos_myr, Decimal("-2348811.50"))

    def test_limit_status_thresholds(self) -> None:
        lim = RiskLimit("FX_SPOT_KL", Decimal("10000000"), Decimal("200000"), Decimal("-100000"))
        self.assertEqual(classify_book_status(Decimal("0.7999"), Decimal("100000"), Decimal("5000"), lim), "OK")
        self.assertEqual(classify_book_status(Decimal("0.8000"), Decimal("100000"), Decimal("5000"), lim), "WARNING")
        self.assertEqual(classify_book_status(Decimal("1.0000"), Decimal("100000"), Decimal("5000"), lim), "BREACH")
        self.assertEqual(classify_book_status(Decimal("0.5000"), Decimal("200000"), Decimal("5000"), lim), "BREACH")
        self.assertEqual(classify_book_status(Decimal("0.5000"), Decimal("50000"), Decimal("-100000"), lim), "BREACH")

    def test_exception_logging_for_duplicates_missing_rates_and_invalid_fields(self) -> None:
        result = run_risk_engine(
            trades_path=ROOT / "data" / "sample_trades_with_exceptions.csv",
            rates_path=ROOT / "data" / "sample_fx_rates.csv",
            limits_path=ROOT / "data" / "risk_limits.csv",
        )
        self.assertEqual(result.total_trades, 1)
        reasons = [e.reason for e in result.exceptions]
        self.assertIn("Duplicate trade_id", reasons)
        self.assertIn("Missing FX rate for pair AUDMYR", reasons)
        self.assertIn("Invalid side HOLD", reasons)
        self.assertIn("Non-positive notional or rate", reasons)

    def test_sample_pack_and_xlsx_live_formulas(self) -> None:
        result = run_risk_engine(
            trades_path=ROOT / "data" / "sample_trades.csv",
            rates_path=ROOT / "data" / "sample_fx_rates.csv",
            limits_path=ROOT / "data" / "risk_limits.csv",
        )
        self.assertEqual(result.total_trades, 18)
        self.assertEqual(len(result.exceptions), 0)
        statuses = {s.book: s.status for s in result.book_summaries}
        self.assertEqual(statuses["FX_SPOT_KL"], "WARNING")
        self.assertEqual(statuses["FX_FWD_MYR"], "BREACH")
        self.assertEqual(statuses["RATES_DESK"], "OK")

        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = write_xlsx_workbook(result, Path(tmpdir) / "Desk_PnL_Risk_Pack.xlsx")
            self.assertTrue(xlsx_path.exists())
            with zipfile.ZipFile(xlsx_path, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("xl/workbook.xml", names)
                self.assertIn("xl/styles.xml", names)
                self.assertIn("xl/worksheets/sheet1.xml", names)
                self.assertIn("xl/worksheets/sheet2.xml", names)
                sheet1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
                sheet2 = zf.read("xl/worksheets/sheet2.xml").decode("utf-8")
                ET.fromstring(sheet1)
                ET.fromstring(sheet2)
                self.assertIn("SUMIFS(", sheet1)
                self.assertIn("INDEX(MarketRates!", sheet2)
                self.assertIn("MATCH(", sheet2)


if __name__ == "__main__":
    unittest.main()
