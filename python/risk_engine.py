"""Decimal-precision trading desk P&L, Net Open Position, VaR, and limit-breach engine."""

from __future__ import annotations

import csv
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Dict, List, Tuple

Z_99_1D = Decimal("2.3263")
STRESS_SHOCK = Decimal("0.01")
WARNING_UTIL_THRESHOLD = Decimal("0.80")


def q2(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


@dataclass(frozen=True)
class FxRate:
    pair: str
    mtm_rate: Decimal
    daily_vol: Decimal
    to_myr_rate: Decimal


@dataclass(frozen=True)
class RiskLimit:
    book: str
    nop_limit_myr: Decimal
    var_99_limit_myr: Decimal
    pnl_stop_loss_myr: Decimal


@dataclass(frozen=True)
class TradeInput:
    trade_id: str
    trade_date: str
    book: str
    pair: str
    side: str
    notional_base: Decimal
    trade_rate: Decimal
    trader: str


@dataclass(frozen=True)
class ValuedTrade:
    trade: TradeInput
    mtm_rate: Decimal
    to_myr_rate: Decimal
    signed_pos_myr: Decimal
    mtm_pnl_myr: Decimal
    stress_1pct_myr: Decimal
    var_99_1d_myr: Decimal


@dataclass(frozen=True)
class TradeException:
    trade_id: str
    reason: str
    raw_row: str


@dataclass(frozen=True)
class BookSummary:
    book: str
    trade_count: int
    nop_myr: Decimal
    nop_limit_myr: Decimal
    nop_util_ratio: Decimal
    mtm_pnl_myr: Decimal
    stress_1pct_myr: Decimal
    var_99_1d_myr: Decimal
    status: str


@dataclass(frozen=True)
class DeskPackResult:
    rates: Dict[str, FxRate]
    limits: Dict[str, RiskLimit]
    valued_trades: List[ValuedTrade]
    exceptions: List[TradeException]
    book_summaries: List[BookSummary]
    total_trades: int
    total_nop_myr: Decimal
    total_nop_limit_myr: Decimal
    total_mtm_pnl_myr: Decimal
    total_stress_1pct_myr: Decimal
    total_var_99_1d_myr: Decimal


def load_fx_rates(path: Path) -> Dict[str, FxRate]:
    rates: Dict[str, FxRate] = {}
    with path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            pair = row["pair"].strip().upper()
            rates[pair] = FxRate(
                pair=pair,
                mtm_rate=Decimal(row["mtm_rate"].strip()),
                daily_vol=Decimal(row["daily_vol"].strip()),
                to_myr_rate=Decimal(row["to_myr_rate"].strip()),
            )
    return rates


def load_risk_limits(path: Path) -> Dict[str, RiskLimit]:
    limits: Dict[str, RiskLimit] = {}
    with path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            book = row["book"].strip()
            limits[book] = RiskLimit(
                book=book,
                nop_limit_myr=Decimal(row["nop_limit_myr"].strip()),
                var_99_limit_myr=Decimal(row["var_99_limit_myr"].strip()),
                pnl_stop_loss_myr=Decimal(row["pnl_stop_loss_myr"].strip()),
            )
    return limits


def validate_and_load_trades(
    trades_path: Path,
    rates: Dict[str, FxRate],
    limits: Dict[str, RiskLimit],
) -> Tuple[List[TradeInput], List[TradeException]]:
    valid: List[TradeInput] = []
    exceptions: List[TradeException] = []
    seen_ids = set()

    with trades_path.open("r", encoding="utf-8", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            raw = ",".join(str(row.get(k, "") or "") for k in (reader.fieldnames or []))
            trade_id = (row.get("trade_id") or "").strip()
            book = (row.get("book") or "").strip()
            pair = (row.get("pair") or "").strip().upper()
            side = (row.get("side") or "").strip().upper()

            if not trade_id:
                exceptions.append(TradeException("MISSING_ID", "Missing trade_id", raw))
                continue
            if trade_id in seen_ids:
                exceptions.append(TradeException(trade_id, "Duplicate trade_id", raw))
                continue
            if pair not in rates:
                exceptions.append(TradeException(trade_id, f"Missing FX rate for pair {pair}", raw))
                continue
            if book not in limits:
                exceptions.append(TradeException(trade_id, f"Unknown book {book}", raw))
                continue
            if side not in ("BUY", "SELL"):
                exceptions.append(TradeException(trade_id, f"Invalid side {side}", raw))
                continue

            try:
                notional = Decimal((row.get("notional_base") or "").strip())
                trade_rate = Decimal((row.get("trade_rate") or "").strip())
            except Exception:
                exceptions.append(TradeException(trade_id, "Non-numeric notional or rate", raw))
                continue

            if notional <= 0 or trade_rate <= 0:
                exceptions.append(TradeException(trade_id, "Non-positive notional or rate", raw))
                continue

            seen_ids.add(trade_id)
            valid.append(
                TradeInput(
                    trade_id=trade_id,
                    trade_date=(row.get("trade_date") or "").strip(),
                    book=book,
                    pair=pair,
                    side=side,
                    notional_base=notional,
                    trade_rate=trade_rate,
                    trader=(row.get("trader") or "").strip(),
                )
            )

    return valid, exceptions


def evaluate_trade(trade: TradeInput, rate: FxRate) -> ValuedTrade:
    direction = Decimal("1") if trade.side == "BUY" else Decimal("-1")
    signed_pos_myr = direction * trade.notional_base * rate.mtm_rate * rate.to_myr_rate
    rate_diff = (rate.mtm_rate - trade.trade_rate) if trade.side == "BUY" else (trade.trade_rate - rate.mtm_rate)
    mtm_pnl_myr = rate_diff * trade.notional_base * rate.to_myr_rate
    stress_1pct_myr = signed_pos_myr * STRESS_SHOCK
    var_99_1d_myr = abs(signed_pos_myr) * rate.daily_vol * Z_99_1D

    return ValuedTrade(
        trade=trade,
        mtm_rate=rate.mtm_rate,
        to_myr_rate=rate.to_myr_rate,
        signed_pos_myr=q2(signed_pos_myr),
        mtm_pnl_myr=q2(mtm_pnl_myr),
        stress_1pct_myr=q2(stress_1pct_myr),
        var_99_1d_myr=q2(var_99_1d_myr),
    )


def classify_book_status(
    nop_util_ratio: Decimal,
    var_99_1d_myr: Decimal,
    mtm_pnl_myr: Decimal,
    limit: RiskLimit,
) -> str:
    if (
        nop_util_ratio >= Decimal("1")
        or var_99_1d_myr >= limit.var_99_limit_myr
        or mtm_pnl_myr <= limit.pnl_stop_loss_myr
    ):
        return "BREACH"
    if (
        nop_util_ratio >= WARNING_UTIL_THRESHOLD
        or var_99_1d_myr >= limit.var_99_limit_myr * WARNING_UTIL_THRESHOLD
    ):
        return "WARNING"
    return "OK"


def run_risk_engine(trades_path: Path, rates_path: Path, limits_path: Path) -> DeskPackResult:
    rates = load_fx_rates(rates_path)
    limits = load_risk_limits(limits_path)
    valid_trades, exceptions = validate_and_load_trades(trades_path, rates, limits)

    valued_trades = [evaluate_trade(t, rates[t.pair]) for t in valid_trades]

    summaries: List[BookSummary] = []
    for book, limit in limits.items():
        book_rows = [vt for vt in valued_trades if vt.trade.book == book]
        nop = q2(sum((vt.signed_pos_myr for vt in book_rows), Decimal("0")))
        pnl = q2(sum((vt.mtm_pnl_myr for vt in book_rows), Decimal("0")))
        stress = q2(sum((vt.stress_1pct_myr for vt in book_rows), Decimal("0")))
        var_99 = q2(sum((vt.var_99_1d_myr for vt in book_rows), Decimal("0")))
        util = (abs(nop) / limit.nop_limit_myr).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        status = classify_book_status(util, var_99, pnl, limit)

        summaries.append(
            BookSummary(
                book=book,
                trade_count=len(book_rows),
                nop_myr=nop,
                nop_limit_myr=limit.nop_limit_myr,
                nop_util_ratio=util,
                mtm_pnl_myr=pnl,
                stress_1pct_myr=stress,
                var_99_1d_myr=var_99,
                status=status,
            )
        )

    total_nop = q2(sum((s.nop_myr for s in summaries), Decimal("0")))
    total_limit = q2(sum((s.nop_limit_myr for s in summaries), Decimal("0")))
    total_pnl = q2(sum((s.mtm_pnl_myr for s in summaries), Decimal("0")))
    total_stress = q2(sum((s.stress_1pct_myr for s in summaries), Decimal("0")))
    total_var = q2(sum((s.var_99_1d_myr for s in summaries), Decimal("0")))

    return DeskPackResult(
        rates=rates,
        limits=limits,
        valued_trades=valued_trades,
        exceptions=exceptions,
        book_summaries=summaries,
        total_trades=len(valued_trades),
        total_nop_myr=total_nop,
        total_nop_limit_myr=total_limit,
        total_mtm_pnl_myr=total_pnl,
        total_stress_1pct_myr=total_stress,
        total_var_99_1d_myr=total_var,
    )


def render_markdown_summary(result: DeskPackResult) -> str:
    lines = [
        "# Global Markets Daily P&L and Risk Summary",
        "",
        "| Book | Trades | Net Open Pos (MYR) | NOP Limit (MYR) | Util % | MtM PnL (MYR) | +1% Stress (MYR) | 1D 99% VaR (MYR) | Status |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---|",
    ]
    for s in result.book_summaries:
        util_pct = f"{(s.nop_util_ratio * Decimal('100')).quantize(Decimal('0.1'))}%"
        lines.append(
            f"| {s.book} | {s.trade_count} | {s.nop_myr:,.2f} | {s.nop_limit_myr:,.2f} | "
            f"{util_pct} | {s.mtm_pnl_myr:,.2f} | {s.stress_1pct_myr:,.2f} | {s.var_99_1d_myr:,.2f} | {s.status} |"
        )
    total_util = (
        f"{((abs(result.total_nop_myr) / result.total_nop_limit_myr) * Decimal('100')).quantize(Decimal('0.1'))}%"
        if result.total_nop_limit_myr
        else "0.0%"
    )
    lines.append(
        f"| **TOTAL DESK** | **{result.total_trades}** | **{result.total_nop_myr:,.2f}** | "
        f"**{result.total_nop_limit_myr:,.2f}** | **{total_util}** | **{result.total_mtm_pnl_myr:,.2f}** | "
        f"**{result.total_stress_1pct_myr:,.2f}** | **{result.total_var_99_1d_myr:,.2f}** | |"
    )
    lines.extend(["", f"Exceptions logged: {len(result.exceptions)}"])
    return "\n".join(lines) + "\n"
