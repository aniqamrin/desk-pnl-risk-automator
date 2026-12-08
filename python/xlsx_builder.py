"""Zero-dependency OOXML (.xlsx) workbook generator with live Excel formulas."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import List, Optional, Sequence
import zipfile
from xml.sax.saxutils import escape

from .risk_engine import DeskPackResult


@dataclass(frozen=True)
class CellSpec:
    value: object
    style: int = 0
    formula: Optional[str] = None
    is_numeric: bool = False


def col_letter(idx_1_based: int) -> str:
    result = ""
    n = idx_1_based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def build_sheet_xml(rows: Sequence[Sequence[CellSpec]], col_widths: Sequence[int]) -> str:
    parts: List[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        "<cols>",
    ]
    for i, width in enumerate(col_widths, start=1):
        parts.append(f'<col min="{i}" max="{i}" width="{width}" customWidth="1"/>')
    parts.append("</cols><sheetData>")

    for r_idx, row in enumerate(rows, start=1):
        parts.append(f'<row r="{r_idx}">')
        for c_idx, cell in enumerate(row, start=1):
            ref = f"{col_letter(c_idx)}{r_idx}"
            if cell.formula is not None:
                f_xml = escape(cell.formula)
                if cell.is_numeric:
                    parts.append(f'<c r="{ref}" s="{cell.style}"><f>{f_xml}</f><v>{cell.value}</v></c>')
                else:
                    v_xml = escape(str(cell.value))
                    parts.append(f'<c r="{ref}" s="{cell.style}" t="str"><f>{f_xml}</f><v>{v_xml}</v></c>')
            elif cell.is_numeric:
                parts.append(f'<c r="{ref}" s="{cell.style}"><v>{cell.value}</v></c>')
            else:
                v_xml = escape(str(cell.value))
                parts.append(f'<c r="{ref}" s="{cell.style}" t="inlineStr"><is><t>{v_xml}</t></is></c>')
        parts.append("</row>")

    parts.append("</sheetData></worksheet>")
    return "".join(parts)


STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="#,##0"/>
    <numFmt numFmtId="165" formatCode="0.0000"/>
    <numFmt numFmtId="166" formatCode="#,##0.00"/>
    <numFmt numFmtId="167" formatCode="0.0%"/>
  </numFmts>
  <fonts count="6">
    <font><sz val="10"/><name val="Calibri"/><color rgb="FF1F2937"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FFFFFFFF"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FF111827"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FF166534"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FF92400E"/></font>
    <font><b/><sz val="10"/><name val="Calibri"/><color rgb="FF991B1B"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border><left/><right/><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="10">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="1" xfId="0" applyFont="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>
"""


def write_xlsx_workbook(result: DeskPackResult, dest_path: Path) -> Path:
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    last_rate_row = 1 + len(result.rates)
    last_trade_row = 1 + len(result.valued_trades)

    # 1. DeskSummary
    sum_rows: List[List[CellSpec]] = [
        [CellSpec("Global Markets Daily P&L & Risk Summary", style=2)],
        [
            CellSpec("Book", style=1),
            CellSpec("Trade Count", style=1),
            CellSpec("Net Open Pos (MYR)", style=1),
            CellSpec("NOP Limit (MYR)", style=1),
            CellSpec("NOP Util %", style=1),
            CellSpec("MtM PnL (MYR)", style=1),
            CellSpec("+1% Stress Shock (MYR)", style=1),
            CellSpec("1D 99% VaR (MYR)", style=1),
            CellSpec("Risk Status", style=1),
        ],
    ]
    for idx, s in enumerate(result.book_summaries):
        r = idx + 3
        limit_row = idx + 2
        status_style = 7 if s.status == "OK" else (8 if s.status == "WARNING" else 9)
        sum_rows.append(
            [
                CellSpec(s.book, style=2),
                CellSpec(s.trade_count, style=3, formula=f"COUNTIF(TradeBlotter!$C$2:$C${last_trade_row},A{r})", is_numeric=True),
                CellSpec(str(s.nop_myr), style=5, formula=f"SUMIFS(TradeBlotter!$K$2:$K${last_trade_row},TradeBlotter!$C$2:$C${last_trade_row},A{r})", is_numeric=True),
                CellSpec(str(s.nop_limit_myr), style=5, formula=f"RiskLimits!B{limit_row}", is_numeric=True),
                CellSpec(str(s.nop_util_ratio), style=6, formula=f"ABS(C{r})/D{r}", is_numeric=True),
                CellSpec(str(s.mtm_pnl_myr), style=5, formula=f"SUMIFS(TradeBlotter!$L$2:$L${last_trade_row},TradeBlotter!$C$2:$C${last_trade_row},A{r})", is_numeric=True),
                CellSpec(str(s.stress_1pct_myr), style=5, formula=f"SUMIFS(TradeBlotter!$M$2:$M${last_trade_row},TradeBlotter!$C$2:$C${last_trade_row},A{r})", is_numeric=True),
                CellSpec(str(s.var_99_1d_myr), style=5, formula=f"ABS(SUMIFS(TradeBlotter!$N$2:$N${last_trade_row},TradeBlotter!$C$2:$C${last_trade_row},A{r}))", is_numeric=True),
                CellSpec(
                    s.status,
                    style=status_style,
                    formula=f'IF(OR(E{r}>=1,H{r}>=RiskLimits!C{limit_row},F{r}<=RiskLimits!D{limit_row}),"BREACH",IF(OR(E{r}>=0.8,H{r}>=RiskLimits!C{limit_row}*0.8),"WARNING","OK"))',
                    is_numeric=False,
                ),
            ]
        )

    last_sum_row = 2 + len(result.book_summaries)
    tot_r = last_sum_row + 1
    tot_util = (abs(result.total_nop_myr) / result.total_nop_limit_myr).quantize(Decimal("0.0001")) if result.total_nop_limit_myr else Decimal("0")
    sum_rows.append(
        [
            CellSpec("TOTAL DESK", style=2),
            CellSpec(result.total_trades, style=3, formula=f"SUM(B3:B{last_sum_row})", is_numeric=True),
            CellSpec(str(result.total_nop_myr), style=5, formula=f"SUM(C3:C{last_sum_row})", is_numeric=True),
            CellSpec(str(result.total_nop_limit_myr), style=5, formula=f"SUM(D3:D{last_sum_row})", is_numeric=True),
            CellSpec(str(tot_util), style=6, formula=f"ABS(C{tot_r})/D{tot_r}", is_numeric=True),
            CellSpec(str(result.total_mtm_pnl_myr), style=5, formula=f"SUM(F3:F{last_sum_row})", is_numeric=True),
            CellSpec(str(result.total_stress_1pct_myr), style=5, formula=f"SUM(G3:G{last_sum_row})", is_numeric=True),
            CellSpec(str(result.total_var_99_1d_myr), style=5, formula=f"SUM(H3:H{last_sum_row})", is_numeric=True),
            CellSpec("", style=2),
        ]
    )

    # 2. TradeBlotter
    blotter_rows: List[List[CellSpec]] = [
        [
            CellSpec("trade_id", style=1),
            CellSpec("trade_date", style=1),
            CellSpec("book", style=1),
            CellSpec("pair", style=1),
            CellSpec("side", style=1),
            CellSpec("notional_base", style=1),
            CellSpec("trade_rate", style=1),
            CellSpec("trader", style=1),
            CellSpec("mtm_rate", style=1),
            CellSpec("to_myr_rate", style=1),
            CellSpec("signed_pos_myr", style=1),
            CellSpec("mtm_pnl_myr", style=1),
            CellSpec("stress_1pct_myr", style=1),
            CellSpec("var_99_1d_myr", style=1),
        ]
    ]
    for idx, vt in enumerate(result.valued_trades):
        r = idx + 2
        t = vt.trade
        blotter_rows.append(
            [
                CellSpec(t.trade_id),
                CellSpec(t.trade_date),
                CellSpec(t.book),
                CellSpec(t.pair),
                CellSpec(t.side),
                CellSpec(str(t.notional_base), style=3, is_numeric=True),
                CellSpec(str(t.trade_rate), style=4, is_numeric=True),
                CellSpec(t.trader),
                CellSpec(str(vt.mtm_rate), style=4, formula=f"INDEX(MarketRates!$B$2:$B${last_rate_row},MATCH(D{r},MarketRates!$A$2:$A${last_rate_row},0))", is_numeric=True),
                CellSpec(str(vt.to_myr_rate), style=4, formula=f"INDEX(MarketRates!$D$2:$D${last_rate_row},MATCH(D{r},MarketRates!$A$2:$A${last_rate_row},0))", is_numeric=True),
                CellSpec(str(vt.signed_pos_myr), style=5, formula=f'IF(E{r}="BUY",1,-1)*F{r}*I{r}*J{r}', is_numeric=True),
                CellSpec(str(vt.mtm_pnl_myr), style=5, formula=f'IF(E{r}="BUY",I{r}-G{r},G{r}-I{r})*F{r}*J{r}', is_numeric=True),
                CellSpec(str(vt.stress_1pct_myr), style=5, formula=f"K{r}*0.01", is_numeric=True),
                CellSpec(str(vt.var_99_1d_myr), style=5, formula=f"ABS(K{r})*INDEX(MarketRates!$C$2:$C${last_rate_row},MATCH(D{r},MarketRates!$A$2:$A${last_rate_row},0))*2.3263", is_numeric=True),
            ]
        )

    # 3. MarketRates
    rate_rows: List[List[CellSpec]] = [
        [CellSpec("pair", style=1), CellSpec("mtm_rate", style=1), CellSpec("daily_vol", style=1), CellSpec("to_myr_rate", style=1)]
    ]
    for fx in result.rates.values():
        rate_rows.append(
            [
                CellSpec(fx.pair),
                CellSpec(str(fx.mtm_rate), style=4, is_numeric=True),
                CellSpec(str(fx.daily_vol), style=4, is_numeric=True),
                CellSpec(str(fx.to_myr_rate), style=4, is_numeric=True),
            ]
        )

    # 4. RiskLimits
    limit_rows: List[List[CellSpec]] = [
        [CellSpec("book", style=1), CellSpec("nop_limit_myr", style=1), CellSpec("var_99_limit_myr", style=1), CellSpec("pnl_stop_loss_myr", style=1)]
    ]
    for lim in result.limits.values():
        limit_rows.append(
            [
                CellSpec(lim.book),
                CellSpec(str(lim.nop_limit_myr), style=5, is_numeric=True),
                CellSpec(str(lim.var_99_limit_myr), style=5, is_numeric=True),
                CellSpec(str(lim.pnl_stop_loss_myr), style=5, is_numeric=True),
            ]
        )

    # 5. ExceptionsLog
    exc_rows: List[List[CellSpec]] = [
        [CellSpec("trade_id", style=1), CellSpec("reason", style=1), CellSpec("raw_row", style=1)]
    ]
    for exc in result.exceptions:
        exc_rows.append([CellSpec(exc.trade_id), CellSpec(exc.reason), CellSpec(exc.raw_row)])

    sheets = [
        ("DeskSummary", sum_rows, [18, 12, 20, 18, 12, 16, 20, 18, 14]),
        ("TradeBlotter", blotter_rows, [18, 12, 14, 10, 8, 16, 12, 10, 12, 12, 18, 16, 18, 18]),
        ("MarketRates", rate_rows, [12, 14, 14, 14]),
        ("RiskLimits", limit_rows, [16, 18, 18, 20]),
        ("ExceptionsLog", exc_rows, [18, 32, 60]),
    ]

    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    workbook_sheets = []
    wb_rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']

    for i, (name, _, _) in enumerate(sheets, start=1):
        content_types.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        workbook_sheets.append(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')

    wb_rels.append(f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    wb_rels.append("</Relationships>")
    content_types.append("</Types>")

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>" + "".join(workbook_sheets) + "</sheets></workbook>"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    with zipfile.ZipFile(dest_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", "".join(content_types))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        zf.writestr("xl/styles.xml", STYLES_XML)
        for i, (_, rows, widths) in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", build_sheet_xml(rows, widths))

    return dest_path
