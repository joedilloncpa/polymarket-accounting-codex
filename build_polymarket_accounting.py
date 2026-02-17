#!/usr/bin/env python3
"""Build a Polymarket accounting workbook from wallet trade export."""

from __future__ import annotations

import argparse
import calendar
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


MONEY_FMT = "$#,##0.00;($#,##0.00);\"-\""
PCT_FMT = "0.00%"
THIN_GRAY = Side(style="thin", color="CCCCCC")
MED_GRAY = Side(style="medium", color="888888")
HEADER_FILL = PatternFill("solid", fgColor="4A4A4A")
SECTION_FILL = PatternFill("solid", fgColor="E8E8E8")
YELLOW_FILL = PatternFill("solid", fgColor="FFFF00")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BASE_FONT = Font(name="Arial", size=10)
TITLE_FONT = Font(name="Arial", size=12, bold=True)
SUBTITLE_FONT = Font(name="Arial", size=10, italic=True, color="666666")
MEMO_FONT = Font(name="Arial", size=9, color="888888")


@dataclass
class Txn:
    timestamp_utc: str
    month: str
    tx_hash: str
    activity: str
    outcome: str
    title: str
    description: str
    shares: float
    price: float
    side: str
    fee: float
    cash_flow: float
    market_slug: str
    market_id: str | None
    outcome_index: str
    market_url: str


@dataclass
class MarketSnapshot:
    market: str
    buy_month: str
    net_shares: float
    gross_cost_basis: float
    cost_of_shares_sold: float
    remaining_cost_basis: float
    sale_proceeds: float
    realized_pl: float
    net_cash_flow: float


@dataclass
class ClosedMarket:
    market: str
    buy_month: str
    resolution_month: str
    cost_basis: float
    proceeds: float
    pnl: float
    net_shares: float


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Build Polymarket accounting workbook")
    p.add_argument("input", help="Path to PTL Trades xlsx")
    p.add_argument("-o", "--output", default="Polymarket_Analysis_generated.xlsx")
    p.add_argument("--sheet", help="Sheet name to read. Defaults to first wallet-history sheet.")
    p.add_argument("--cutoff", help="Reporting month cutoff YYYY-MM (default: previous calendar month).")
    p.add_argument(
        "--wallet",
        default="(unknown wallet)",
        help="Wallet address shown in report headers.",
    )
    return p.parse_args()


def previous_month(today: datetime) -> str:
    y = today.year
    m = today.month - 1
    if m == 0:
        y -= 1
        m = 12
    return f"{y:04d}-{m:02d}"


def float_or_zero(v: Any) -> float:
    try:
        if v is None or v == "":
            return 0.0
        return float(v)
    except Exception:
        return 0.0


def as_text(v: Any) -> str:
    if v is None:
        return ""
    return str(v)


def pick_sheet_name(wb, explicit: str | None) -> str:
    if explicit:
        if explicit not in wb.sheetnames:
            raise ValueError(f"Sheet '{explicit}' not found")
        return explicit
    for name in wb.sheetnames:
        if name.startswith("wallet-history-"):
            return name
    return wb.sheetnames[0]


def read_transactions(path: str, sheet_name: str) -> list[Txn]:
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    idx = {h: i for i, h in enumerate(headers) if h}

    required = [
        "timestamp_utc",
        "activity_type",
        "side",
        "title",
        "outcome",
        "shares",
        "price_probability",
        "cash_flow_usd",
        "market_id",
        "slug",
    ]
    missing = [c for c in required if c not in idx]
    if missing:
        raise ValueError(f"Missing expected input columns: {missing}")

    txns: list[Txn] = []
    for r in range(2, ws.max_row + 1):
        row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if all(v is None for v in row):
            continue

        ts = as_text(row[idx["timestamp_utc"]])
        if len(ts) < 7:
            continue

        market_id_raw = row[idx["market_id"]]
        market_id = None if market_id_raw in (None, "", "None") else as_text(market_id_raw)
        tx_hash = as_text(row[idx.get("transaction_hash", idx.get("timestamp_unix", 0))])

        txns.append(
            Txn(
                timestamp_utc=ts,
                month=ts[:7],
                tx_hash=tx_hash,
                activity=as_text(row[idx["activity_type"]]),
                outcome=as_text(row[idx["outcome"]]),
                title=as_text(row[idx["title"]]),
                description=as_text(row[idx["side"]]),
                shares=float_or_zero(row[idx["shares"]]),
                price=float_or_zero(row[idx["price_probability"]]),
                side=as_text(row[idx["side"]]),
                fee=0.0,
                cash_flow=float_or_zero(row[idx["cash_flow_usd"]]),
                market_slug=as_text(row[idx["slug"]]),
                market_id=market_id,
                outcome_index=as_text(row[idx.get("token_id", idx.get("outcome", 0))]),
                market_url=as_text(row[idx.get("market_url", idx.get("slug", 0))]),
            )
        )
    return txns


def month_label(month: str) -> str:
    year = int(month[:4])
    mon = int(month[5:7])
    return f"{calendar.month_abbr[mon]} {year}"


def market_groups(txns: list[Txn]) -> dict[str, list[Txn]]:
    groups: dict[str, list[Txn]] = defaultdict(list)
    for t in txns:
        if t.activity == "DEPOSIT":
            continue
        if t.market_id is None:
            continue
        groups[t.market_id].append(t)
    return groups


def calc_market_snapshots(txns: list[Txn], share_threshold: float = 0.05) -> tuple[list[MarketSnapshot], list[ClosedMarket]]:
    open_rows: list[MarketSnapshot] = []
    closed_rows: list[ClosedMarket] = []

    groups = market_groups(txns)
    for _, rows in groups.items():
        rows_sorted = sorted(rows, key=lambda x: x.timestamp_utc)
        buys = [x for x in rows_sorted if x.activity == "BUY"]
        sells = [x for x in rows_sorted if x.activity == "SELL"]
        losses = [x for x in rows_sorted if x.activity == "LOSS_EXPIRY"]
        redempt = [x for x in rows_sorted if x.activity == "REDEMPTION"]

        total_bought_shares = sum(x.shares for x in buys)
        gross_cost_basis = sum(abs(x.cash_flow) for x in buys)
        shares_sold = sum(x.shares for x in sells)
        sale_proceeds = sum(x.cash_flow for x in sells)

        avg_cost = (gross_cost_basis / total_bought_shares) if total_bought_shares else 0.0
        cost_of_sold = shares_sold * avg_cost
        remaining_cost_basis = gross_cost_basis - cost_of_sold
        realized_pl = sale_proceeds - cost_of_sold

        net_shares = (
            sum(x.shares for x in buys)
            - sum(x.shares for x in sells)
            - sum(x.shares for x in losses)
            - sum(x.shares for x in redempt)
        )

        buy_months = [x.month for x in buys] or [rows_sorted[0].month]
        buy_month = min(buy_months)

        if net_shares >= share_threshold:
            open_rows.append(
                MarketSnapshot(
                    market=rows_sorted[0].title,
                    buy_month=buy_month,
                    net_shares=net_shares,
                    gross_cost_basis=gross_cost_basis,
                    cost_of_shares_sold=cost_of_sold,
                    remaining_cost_basis=remaining_cost_basis,
                    sale_proceeds=sale_proceeds,
                    realized_pl=realized_pl,
                    net_cash_flow=sum(x.cash_flow for x in rows_sorted),
                )
            )
        else:
            proceeds = sum(x.cash_flow for x in sells) + sum(x.cash_flow for x in redempt)
            cost_basis = sum(abs(x.cash_flow) for x in buys)
            pnl = proceeds - cost_basis
            closed_rows.append(
                ClosedMarket(
                    market=rows_sorted[0].title,
                    buy_month=buy_month,
                    resolution_month=max(x.month for x in rows_sorted),
                    cost_basis=cost_basis,
                    proceeds=proceeds,
                    pnl=pnl,
                    net_shares=net_shares,
                )
            )

    open_rows.sort(key=lambda x: x.remaining_cost_basis, reverse=True)
    closed_rows.sort(key=lambda x: (x.resolution_month, x.pnl), reverse=True)
    return open_rows, closed_rows


def calc_monthly_snapshots(txns: list[Txn], months: list[str]) -> dict[str, dict[str, float | int]]:
    snapshots: dict[str, dict[str, float | int]] = {}
    for m in months:
        month_txns = [t for t in txns if t.month <= m]
        open_rows, closed_rows = calc_market_snapshots(month_txns)

        closed_in_month = [c for c in closed_rows if c.resolution_month == m]
        redemption = sum(t.cash_flow for t in month_txns if t.month == m and t.activity == "REDEMPTION" and t.market_id is None)
        deposits = sum(t.cash_flow for t in month_txns if t.month == m and t.activity == "DEPOSIT")
        withdrawals = abs(sum(t.cash_flow for t in month_txns if t.month == m and t.activity == "WITHDRAWAL"))
        buys = sum(t.cash_flow for t in month_txns if t.month == m and t.activity == "BUY")
        sells = sum(t.cash_flow for t in month_txns if t.month == m and t.activity == "SELL")
        losses = sum(1 for t in month_txns if t.month == m and t.activity == "LOSS_EXPIRY")

        snapshots[m] = {
            "deposits": deposits,
            "withdrawals": withdrawals,
            "closed_count": len(closed_in_month),
            "wins": sum(1 for x in closed_in_month if x.pnl > 0),
            "losses": sum(1 for x in closed_in_month if x.pnl < 0),
            "closed_pnl": sum(x.pnl for x in closed_in_month),
            "redemption_pnl": redemption,
            "open_partial_sale_pnl": sum(x.realized_pl for x in open_rows),
            "open_positions": len(open_rows),
            "ending_cost_basis": sum(x.remaining_cost_basis for x in open_rows),
            "buys": buys,
            "sells": sells,
            "loss_exp_count": losses,
            "open_gross_cost_basis": sum(x.gross_cost_basis for x in open_rows),
        }
    return snapshots


def style_title(ws, cell: str):
    ws[cell].font = TITLE_FONT


def style_subtitle(ws, cell: str):
    ws[cell].font = SUBTITLE_FONT


def apply_header(ws, row: int, start_col: int, end_col: int):
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row, c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=THIN_GRAY)


def apply_data_row(ws, row: int, start_col: int, end_col: int):
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row, c)
        if cell.font is None or cell.font == Font():
            cell.font = BASE_FONT
        cell.border = Border(bottom=THIN_GRAY)


def apply_total_row(ws, row: int, start_col: int, end_col: int):
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row, c)
        cell.font = Font(name="Arial", size=10, bold=True)
        cell.border = Border(top=MED_GRAY, bottom=Side(style="double", color="666666"))


def color_pnl(ws, col: str, start_row: int, end_row: int):
    ws.conditional_formatting.add(
        f"{col}{start_row}:{col}{end_row}",
        CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="006600")),
    )
    ws.conditional_formatting.add(
        f"{col}{start_row}:{col}{end_row}",
        CellIsRule(operator="lessThan", formula=["0"], font=Font(color="CC0000")),
    )


def build_monthly_summary(wb: Workbook, months: list[str], snaps: dict[str, dict[str, float | int]], as_of_month: str):
    ws = wb.create_sheet("Monthly Summary")
    ws["A1"] = f"Polymarket Account — Monthly Summary (through {month_label(as_of_month)})"
    style_title(ws, "A1")

    headers = [
        "Month",
        "Deposits",
        "Withdrawals",
        "Net Funding",
        "Closed Wagers",
        "Wins",
        "Losses",
        "Closed P&L",
        "Redemption P&L",
        "Open Partial-Sale P&L",
        "Total Realized P&L",
        "Open Positions",
        "Ending Cost Basis\n(Remaining)",
        "Cumulative P&L",
    ]
    for i, h in enumerate(headers, start=1):
        ws.cell(3, i, h)
    apply_header(ws, 3, 1, 14)

    row = 4
    for m in months:
        s = snaps[m]
        ws.cell(row, 1, m)
        ws.cell(row, 2, s["deposits"])
        ws.cell(row, 3, s["withdrawals"])
        ws.cell(row, 4, f"=B{row}-C{row}")
        ws.cell(row, 5, s["closed_count"])
        ws.cell(row, 6, s["wins"])
        ws.cell(row, 7, s["losses"])
        ws.cell(row, 8, s["closed_pnl"])
        ws.cell(row, 9, s["redemption_pnl"])
        ws.cell(row, 10, s["open_partial_sale_pnl"])
        ws.cell(row, 11, f"=H{row}+I{row}+J{row}")
        ws.cell(row, 12, s["open_positions"])
        ws.cell(row, 13, s["ending_cost_basis"])
        ws.cell(row, 14, f"=K{row}" if row == 4 else f"=N{row-1}+K{row}")
        apply_data_row(ws, row, 1, 14)
        row += 1

    total_row = row
    ws.cell(total_row, 1, "TOTAL")
    for c in [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]:
        col = get_column_letter(c)
        ws.cell(total_row, c, f"=SUM({col}4:{col}{total_row-1})")
    ws.cell(total_row, 14, f"=N{total_row-1}")
    apply_total_row(ws, total_row, 1, 14)

    for r in range(4, total_row + 1):
        for c in [2, 3, 4, 8, 9, 10, 11, 13, 14]:
            ws.cell(r, c).number_format = MONEY_FMT
    color_pnl(ws, "H", 4, total_row - 1)
    color_pnl(ws, "I", 4, total_row - 1)
    color_pnl(ws, "J", 4, total_row - 1)
    color_pnl(ws, "K", 4, total_row - 1)
    color_pnl(ws, "N", 4, total_row - 1)

    widths = [10, 14, 14, 14, 14, 10, 10, 14, 14, 19, 16, 14, 18, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_closed_wagers(wb: Workbook, closed_rows: list[ClosedMarket], as_of_month: str):
    ws = wb.create_sheet("Closed Wagers")
    ws["A1"] = f"Closed Wager Positions (Resolved through {month_label(as_of_month)})"
    style_title(ws, "A1")
    headers = ["Market", "Buy Month", "Resolution Month", "Cost Basis", "Proceeds", "P&L", "Net Shares", "Result"]
    for i, h in enumerate(headers, start=1):
        ws.cell(3, i, h)
    apply_header(ws, 3, 1, 8)

    row = 4
    for c in closed_rows:
        ws.cell(row, 1, c.market)
        ws.cell(row, 2, c.buy_month)
        ws.cell(row, 3, c.resolution_month)
        ws.cell(row, 4, c.cost_basis)
        ws.cell(row, 5, c.proceeds)
        ws.cell(row, 6, f"=E{row}-D{row}")
        ws.cell(row, 7, c.net_shares)
        ws.cell(row, 8, "Win" if c.pnl > 0 else ("Loss" if c.pnl < 0 else "Break-even"))
        apply_data_row(ws, row, 1, 8)
        row += 1

    total_row = row
    ws.cell(total_row, 1, "TOTAL")
    for col in [4, 5, 6]:
        letter = get_column_letter(col)
        ws.cell(total_row, col, f"=SUM({letter}4:{letter}{total_row-1})")
    apply_total_row(ws, total_row, 1, 8)

    for r in range(4, total_row + 1):
        for c in [4, 5, 6]:
            ws.cell(r, c).number_format = MONEY_FMT
    color_pnl(ws, "F", 4, total_row - 1)

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 15
    for c in ["D", "E", "F", "G", "H"]:
        ws.column_dimensions[c].width = 14


def build_open_wagers(wb: Workbook, open_rows: list[MarketSnapshot], as_of_month: str) -> int:
    ws = wb.create_sheet("Open Wagers")
    last_day = calendar.monthrange(int(as_of_month[:4]), int(as_of_month[5:7]))[1]
    as_of_str = datetime.strptime(f"{as_of_month}-{last_day}", "%Y-%m-%d").strftime("%b %d, %Y")
    ws["A1"] = f"Open Wager Positions (as of {as_of_str})"
    style_title(ws, "A1")

    headers = [
        "Market",
        "Buy Month",
        "Net Shares",
        "Gross Cost Basis",
        "Cost of Shares Sold",
        "Remaining Cost Basis",
        "Sale Proceeds",
        "Realized P&L\n(Partial Sales)",
        "Net Cash Flow",
        "Notes",
    ]
    for i, h in enumerate(headers, start=1):
        ws.cell(3, i, h)
    apply_header(ws, 3, 1, 10)

    row = 4
    for o in open_rows:
        ws.cell(row, 1, o.market)
        ws.cell(row, 2, o.buy_month)
        ws.cell(row, 3, o.net_shares)
        ws.cell(row, 4, o.gross_cost_basis)
        ws.cell(row, 5, o.cost_of_shares_sold)
        ws.cell(row, 6, f"=D{row}-E{row}")
        ws.cell(row, 7, o.sale_proceeds)
        ws.cell(row, 8, f"=G{row}-E{row}")
        ws.cell(row, 9, o.net_cash_flow)
        ws.cell(row, 10, "Partially sold - profit taken" if o.sale_proceeds > 0 else "Capital at risk")
        apply_data_row(ws, row, 1, 10)
        row += 1

    total_row = row
    ws.cell(total_row, 1, "TOTAL")
    for c in [4, 5, 6, 7, 8, 9]:
        letter = get_column_letter(c)
        ws.cell(total_row, c, f"=SUM({letter}4:{letter}{total_row-1})")
    apply_total_row(ws, total_row, 1, 10)

    for r in range(4, total_row + 1):
        for c in [4, 5, 6, 7, 8, 9]:
            ws.cell(r, c).number_format = MONEY_FMT
    color_pnl(ws, "H", 4, total_row - 1)

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 12
    for c in ["D", "E", "F", "G", "H", "I"]:
        ws.column_dimensions[c].width = 16
    ws.column_dimensions["J"].width = 28
    return total_row


def build_cash_flow_detail(wb: Workbook, months: list[str], snaps: dict[str, dict[str, float | int]]):
    ws = wb.create_sheet("Cash Flow Detail")
    ws["A1"] = "Monthly Cash Flow Breakdown"
    style_title(ws, "A1")

    headers = ["Month", "Deposits", "Wager Purchases", "Wager Sales", "Redemptions", "Loss Expiries", "Net Cash Flow"]
    for i, h in enumerate(headers, start=1):
        ws.cell(3, i, h)
    apply_header(ws, 3, 1, 7)

    row = 4
    for m in months:
        s = snaps[m]
        ws.cell(row, 1, m)
        ws.cell(row, 2, s["deposits"])
        ws.cell(row, 3, s["buys"])
        ws.cell(row, 4, s["sells"])
        ws.cell(row, 5, s["redemption_pnl"])
        ws.cell(row, 6, f"{int(s['loss_exp_count'])} events")
        ws.cell(row, 7, f"=SUM(B{row}:E{row})")
        apply_data_row(ws, row, 1, 7)
        row += 1

    for r in range(4, row):
        for c in [2, 3, 4, 5, 7]:
            ws.cell(r, c).number_format = MONEY_FMT

    ws.column_dimensions["A"].width = 12
    for c in ["B", "C", "D", "E", "F", "G"]:
        ws.column_dimensions[c].width = 16


def build_onchain_validation(
    wb: Workbook,
    months: list[str],
    snaps: dict[str, dict[str, float | int]],
    wallet: str,
    open_total_row: int,
):
    ws = wb.create_sheet("On-Chain Validation")
    ws["A1"] = "On-Chain Balance Validation"
    ws["A2"] = f"Polymarket Wallet: {wallet}"
    ws["A3"] = "Chain: Polygon PoS | Collateral: USDC.e | Positions: ERC-1155 Conditional Tokens"
    style_title(ws, "A1")
    style_subtitle(ws, "A2")
    style_subtitle(ws, "A3")

    ws["A5"] = "EXPECTED BALANCES (from Wallet Export)"
    ws["A5"].font = Font(name="Arial", size=10, bold=True)
    ws["A5"].fill = SECTION_FILL

    headers = [
        "Month End",
        "Deposits",
        "Buys (Out)",
        "Sells (In)",
        "Redemptions",
        "Month Net CF",
        "Cumulative Free Cash",
        "Open Positions\nGross Cost Basis",
        "Open Positions\nRemaining Cost Basis",
    ]
    for i, h in enumerate(headers, start=1):
        ws.cell(6, i, h)
    apply_header(ws, 6, 1, 9)

    report_months = [m for m in months if abs(float(snaps[m]["deposits"])) + abs(float(snaps[m]["buys"])) + abs(float(snaps[m]["sells"])) + abs(float(snaps[m]["redemption_pnl"])) > 0]
    if not report_months:
        report_months = months

    row = 7
    for i, m in enumerate(report_months):
        s = snaps[m]
        ws.cell(row, 1, month_label(m))
        ws.cell(row, 2, s["deposits"])
        ws.cell(row, 3, s["buys"])
        ws.cell(row, 4, s["sells"])
        ws.cell(row, 5, s["redemption_pnl"])
        ws.cell(row, 6, f"=SUM(B{row}:E{row})")
        ws.cell(row, 7, f"=F{row}" if i == 0 else f"=G{row-1}+F{row}")
        if i == len(report_months) - 1:
            ws.cell(row, 8, f"='Open Wagers'!D{open_total_row}")
            ws.cell(row, 9, f"='Open Wagers'!F{open_total_row}")
        else:
            ws.cell(row, 8, s["open_gross_cost_basis"])
            ws.cell(row, 9, s["ending_cost_basis"])
        apply_data_row(ws, row, 1, 9)
        row += 1

    recon_header_row = row + 1
    ws.cell(recon_header_row, 1, "ON-CHAIN RECONCILIATION")
    ws.cell(recon_header_row, 1).font = Font(name="Arial", size=10, bold=True)
    ws.cell(recon_header_row, 1).fill = SECTION_FILL

    recon_cols_row = recon_header_row + 1
    recon_headers = [
        "Month End",
        "Expected Free Cash\n(USDC.e)",
        "Actual USDC.e\n(from PolygonScan)",
        "Variance",
        "Variance %",
        "Status",
    ]
    for i, h in enumerate(recon_headers, start=1):
        ws.cell(recon_cols_row, i, h)
    apply_header(ws, recon_cols_row, 1, 6)

    recon_start = recon_cols_row + 1
    for i, _ in enumerate(report_months):
        src = 7 + i
        r = recon_start + i
        ws.cell(r, 1, f"=A{src}")
        ws.cell(r, 2, f"=G{src}")
        ws.cell(r, 3, "")
        ws.cell(r, 4, f"=IF(C{r}<>\"\",C{r}-B{r},\"\")")
        ws.cell(r, 5, f"=IF(C{r}<>\"\",(C{r}-B{r})/B{r},\"\")")
        ws.cell(r, 6, f"=IF(C{r}=\"\",\"⏳ Pending\",IF(ABS(D{r})<1,\"✅ Reconciled\",IF(ABS(D{r})<10,\"⚠️ Minor Diff\",\"❌ Material Diff\")))")
        ws.cell(r, 3).fill = YELLOW_FILL
        apply_data_row(ws, r, 1, 6)

    for r in range(7, row):
        for c in [2, 3, 4, 5, 6, 7, 8, 9]:
            ws.cell(r, c).number_format = MONEY_FMT if c != 5 else PCT_FMT
    for r in range(recon_start, recon_start + len(report_months)):
        for c in [2, 3, 4]:
            ws.cell(r, c).number_format = MONEY_FMT
        ws.cell(r, 5).number_format = PCT_FMT

    proof_row = recon_start + len(report_months) + 2
    ws.cell(proof_row, 1, "PROOF OF RESERVES")
    ws.cell(proof_row, 1).font = Font(name="Arial", size=10, bold=True)
    ws.cell(proof_row, 1).fill = SECTION_FILL

    ws.cell(proof_row + 1, 1, "Item")
    for i, m in enumerate(report_months, start=2):
        ws.cell(proof_row + 1, i, month_label(m))
    apply_header(ws, proof_row + 1, 1, 1 + len(report_months))

    items = [
        "Total Deposits (Cumulative)",
        "Free Cash (USDC.e)",
        "Remaining Cost Basis",
        "Account Value",
        "Total Realized P&L",
        "Deposits + Realized P&L",
        "Variance (should be $0)",
    ]
    for i, label in enumerate(items, start=proof_row + 2):
        ws.cell(i, 1, label)

    monthly_summary_row = {m: 4 + idx for idx, m in enumerate(months)}
    for i, m in enumerate(report_months, start=2):
        src = 7 + (i - 2)
        if i == 2:
            ws.cell(proof_row + 2, i, f"=B{src}")
        else:
            prev_col = get_column_letter(i - 1)
            ws.cell(proof_row + 2, i, f"={prev_col}{proof_row+2}+B{src}")
        ws.cell(proof_row + 3, i, f"=G{src}")
        ws.cell(proof_row + 4, i, f"=I{src}")
        ws.cell(proof_row + 5, i, f"={get_column_letter(i)}{proof_row+3}+{get_column_letter(i)}{proof_row+4}")
        ws.cell(proof_row + 6, i, f"='Monthly Summary'!N{monthly_summary_row[m]}")
        ws.cell(proof_row + 7, i, f"={get_column_letter(i)}{proof_row+2}+{get_column_letter(i)}{proof_row+6}")
        ws.cell(proof_row + 8, i, f"={get_column_letter(i)}{proof_row+5}-{get_column_letter(i)}{proof_row+7}")

    for r in range(proof_row + 2, proof_row + 9):
        for c in range(2, 2 + len(report_months)):
            ws.cell(r, c).number_format = MONEY_FMT
            apply_data_row(ws, r, 1, 1 + len(report_months))

    ws.column_dimensions["A"].width = 32
    for c in range(2, 10):
        ws.column_dimensions[get_column_letter(c)].width = 18


def build_raw_data(wb: Workbook, txns: list[Txn]):
    ws = wb.create_sheet("Raw Data")
    headers = [
        "timestamp_utc",
        "tx_hash",
        "activity",
        "outcome",
        "title",
        "description",
        "shares",
        "price",
        "side",
        "fee",
        "cash_flow",
        "market_slug",
        "market_id",
        "outcome_index",
        "market_url",
    ]
    for c, h in enumerate(headers, start=1):
        ws.cell(1, c, h)
    apply_header(ws, 1, 1, 15)

    for r, t in enumerate(txns, start=2):
        ws.cell(r, 1, t.timestamp_utc)
        ws.cell(r, 2, t.tx_hash)
        ws.cell(r, 3, t.activity)
        ws.cell(r, 4, t.outcome)
        ws.cell(r, 5, t.title)
        ws.cell(r, 6, t.description)
        ws.cell(r, 7, t.shares)
        ws.cell(r, 8, t.price)
        ws.cell(r, 9, t.side)
        ws.cell(r, 10, t.fee)
        ws.cell(r, 11, t.cash_flow)
        ws.cell(r, 12, t.market_slug)
        ws.cell(r, 13, t.market_id)
        ws.cell(r, 14, t.outcome_index)
        ws.cell(r, 15, t.market_url)

    for c in range(1, 16):
        ws.column_dimensions[get_column_letter(c)].width = 18
    ws.column_dimensions["E"].width = 55
    ws.column_dimensions["F"].width = 18
    ws.column_dimensions["O"].width = 40


def build_journal_entries(
    wb: Workbook,
    months: list[str],
    snaps: dict[str, dict[str, float | int]],
    wallet: str,
):
    ws = wb.create_sheet("Journal Entries")
    ws["A1"] = "Polymarket — Summarized Monthly Journal Entries"
    ws["A2"] = f"Wallet: {wallet} · Polygon PoS · USDC.e"
    ws["A3"] = "Basis: Average cost method · Monthly summary level"
    style_title(ws, "A1")
    style_subtitle(ws, "A2")
    style_subtitle(ws, "A3")

    headers = ["Date", "JE #", "Account", "Debit", "Credit", "Memo"]
    for i, h in enumerate(headers, start=1):
        ws.cell(5, i, h)
    apply_header(ws, 5, 1, 6)

    summary_row = {m: 4 + i for i, m in enumerate(months)}
    cf_row = {m: 4 + i for i, m in enumerate(months)}

    row = 6
    je_num = 1
    for m in months:
        y, mon = int(m[:4]), int(m[5:])
        ws.cell(row, 1, datetime(y, mon, 1).strftime("%B %Y").upper())
        ws.cell(row, 1).font = Font(name="Arial", size=10, bold=True)
        row += 1

        s = snaps[m]
        deposit_row = None
        if abs(float(s["deposits"])) > 0.0000001:
            deposit_row = row + 1
            ws.cell(row + 1, 1, datetime(y, mon, 1).strftime("%m/%d/%Y"))
            ws.cell(row + 1, 2, f"JE-{je_num}")
            ws.cell(row + 1, 3, "USDC.e Wallet — Polygon")
            ws.cell(row + 1, 4, f"='Cash Flow Detail'!B{cf_row[m]}")
            ws.cell(row + 1, 6, "Deposit to Polymarket wallet via Polygon bridge")
            ws.cell(row + 2, 3, "    Cash & Cash Equivalents (Bank)")
            ws.cell(row + 2, 5, f"=D{row+1}")
            je_num += 1
            row += 4

        purchase_row = row + 1
        ws.cell(row + 1, 1, datetime(y, mon, calendar.monthrange(y, mon)[1]).strftime("%m/%d/%Y"))
        ws.cell(row + 1, 2, f"JE-{je_num}")
        ws.cell(row + 1, 3, "Prediction Market Positions")
        ws.cell(row + 1, 4, f"=ABS('Cash Flow Detail'!C{cf_row[m]})")
        ws.cell(row + 1, 6, "Monthly wager purchases")
        ws.cell(row + 2, 3, "    USDC.e Wallet — Polygon")
        ws.cell(row + 2, 5, f"=D{row+1}")
        je_num += 1
        row += 4

        settled_row = row + 1
        total_realized_ref = f"'Monthly Summary'!K{summary_row[m]}"
        closed_plus_partial_ref = f"'Monthly Summary'!H{summary_row[m]}+'Monthly Summary'!J{summary_row[m]}"

        ws.cell(row + 1, 1, datetime(y, mon, calendar.monthrange(y, mon)[1]).strftime("%m/%d/%Y"))
        ws.cell(row + 1, 2, f"JE-{je_num}")
        ws.cell(row + 1, 3, "USDC.e Wallet — Polygon")
        ws.cell(row + 1, 4, f"='Cash Flow Detail'!D{cf_row[m]}")
        if float(s["closed_pnl"]) + float(s["open_partial_sale_pnl"]) >= 0:
            ws.cell(row + 2, 3, "    Realized Gain — Prediction Markets")
            ws.cell(row + 2, 5, f"={closed_plus_partial_ref}")
            ws.cell(row + 3, 3, "    Prediction Market Positions")
            ws.cell(row + 3, 5, f"=D{row+1}-E{row+2}")
            ws.cell(row + 1, 6, "Sales + settlements: cost basis removed = proceeds - gain")
            row += 5
        else:
            ws.cell(row + 2, 3, "Realized Loss — Prediction Markets")
            ws.cell(row + 2, 4, f"=ABS({total_realized_ref})")
            ws.cell(row + 3, 3, "    Prediction Market Positions")
            ws.cell(row + 3, 5, f"=D{row+1}+D{row+2}")
            ws.cell(row + 1, 6, "Settlements: loss expiries + position sales")
            row += 5
        je_num += 1

        redemption_row = None
        if abs(float(s["redemption_pnl"])) > 0.0000001:
            redemption_row = row + 1
            ws.cell(row + 1, 1, datetime(y, mon, calendar.monthrange(y, mon)[1]).strftime("%m/%d/%Y"))
            ws.cell(row + 1, 2, f"JE-{je_num}")
            ws.cell(row + 1, 3, "USDC.e Wallet — Polygon")
            ws.cell(row + 1, 4, f"='Monthly Summary'!I{summary_row[m]}")
            ws.cell(row + 1, 6, "Winning bet redemptions (\"Position Redeemed\" entries)")
            ws.cell(row + 2, 3, "    Realized Gain — Redemptions")
            ws.cell(row + 2, 5, f"=D{row+1}")
            je_num += 1
            row += 4

        # Month-end balance proof
        ws.cell(row, 3, "Month-End Balance Proof")
        ws.cell(row, 3).font = Font(name="Arial", size=10, bold=True)
        row += 1

        usdc_row = row
        pos_row = row + 1
        assets_row = row + 2
        cap_row = row + 3
        pnl_row = row + 4
        eq_row = row + 5
        var_row = row + 6

        dep_ref = f"D{deposit_row}" if deposit_row else "0"
        red_ref = f"D{redemption_row}" if redemption_row else "0"

        ws.cell(usdc_row, 3, "USDC.e Wallet — Polygon")
        ws.cell(usdc_row, 4, f"={dep_ref}-E{purchase_row+1}+D{settled_row}+{red_ref}")
        ws.cell(usdc_row, 6, " JE deposits - JE purchases + JE settlements + JE redemptions")

        ws.cell(pos_row, 3, "Prediction Market Positions (Remaining CB)")
        ws.cell(pos_row, 4, f"=D{purchase_row}-E{settled_row+2}")
        ws.cell(pos_row, 6, " JE purchases - positions credited in settlements")

        ws.cell(assets_row, 3, "Total Assets")
        ws.cell(assets_row, 4, f"=D{usdc_row}+D{pos_row}")

        ws.cell(cap_row, 3, "Contributed Capital (Deposits)")
        ws.cell(cap_row, 5, f"={dep_ref}")

        ws.cell(pnl_row, 3, "Cumulative Realized P&L")
        ws.cell(pnl_row, 5, f"='Monthly Summary'!N{summary_row[m]}")

        ws.cell(eq_row, 3, "Total Equity")
        ws.cell(eq_row, 5, f"=E{cap_row}+E{pnl_row}")

        ws.cell(var_row, 3, "Variance (Assets - Equity)")
        ws.cell(var_row, 4, f"=D{assets_row}-E{eq_row}")

        for r in [usdc_row, pos_row, assets_row, cap_row, pnl_row, eq_row, var_row]:
            ws.cell(r, 6).font = MEMO_FONT

        ws.cell(assets_row, 4).border = Border(bottom=Side(style="double", color="666666"))
        ws.cell(eq_row, 5).border = Border(bottom=Side(style="double", color="666666"))

        row += 8

    for r in range(6, row + 1):
        apply_data_row(ws, r, 1, 6)
        for c in [4, 5]:
            ws.cell(r, c).number_format = MONEY_FMT

    ws.column_dimensions["A"].width = 13
    ws.column_dimensions["B"].width = 9
    ws.column_dimensions["C"].width = 44
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 52


def relink_monthly_to_open(wb: Workbook, months: list[str], open_total_row: int):
    ws = wb["Monthly Summary"]
    last_row = 4 + len(months) - 1
    ws.cell(last_row, 13, f"='Open Wagers'!F{open_total_row}")


def apply_global_font(wb: Workbook):
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                if cell.value is None:
                    continue
                if cell.font is None or cell.font == Font():
                    cell.font = BASE_FONT


def main():
    args = parse_args()

    wb_in = load_workbook(args.input, read_only=True)
    sheet_name = pick_sheet_name(wb_in, args.sheet)

    txns_all = read_transactions(args.input, sheet_name)
    cutoff = args.cutoff or previous_month(datetime.utcnow())
    txns = [t for t in txns_all if t.month <= cutoff]
    txns.sort(key=lambda x: x.timestamp_utc)

    months = sorted({t.month for t in txns})
    if not months:
        raise ValueError("No transactions remain after cutoff")

    snaps = calc_monthly_snapshots(txns, months)
    open_rows, closed_rows = calc_market_snapshots(txns)

    wb = Workbook()
    wb.remove(wb.active)

    build_monthly_summary(wb, months, snaps, cutoff)
    build_closed_wagers(wb, closed_rows, cutoff)
    open_total_row = build_open_wagers(wb, open_rows, cutoff)
    build_cash_flow_detail(wb, months, snaps)
    build_onchain_validation(wb, months, snaps, args.wallet, open_total_row)
    build_raw_data(wb, txns)
    build_journal_entries(wb, months, snaps, args.wallet)
    relink_monthly_to_open(wb, months, open_total_row)
    apply_global_font(wb)

    wb.save(args.output)
    print(f"Built {args.output} from {args.input} [{sheet_name}] cutoff={cutoff}")


if __name__ == "__main__":
    main()
