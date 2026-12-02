from __future__ import annotations
import argparse
import csv
import json
import re
from collections import defaultdict
from datetime import datetime, date, time, timedelta, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

IST = timezone(timedelta(hours=5, minutes=30))
UTC = timezone.utc
TRADE_COLUMNS = ["trade_id", "source", "symbol", "asset_class", "close_date", "close_time", "quantity", "pnl_native", "currency", "pnl_inr"]
VIOLATION_COLUMNS = ["date", "rule_id", "detail"]
CENT = Decimal("0.01")


def money(value: Any) -> Decimal:
    if value is None or (isinstance(value, str) and not value.strip()):
        return Decimal("0")
    if isinstance(value, str):
        value = value.replace(",", "").strip()
    try:
        return Decimal(str(value)).quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"Invalid monetary value: {value!r}") from exc


def number(value: Any) -> Decimal:
    if value is None or (isinstance(value, str) and not value.strip()):
        return Decimal("0")
    try:
        return Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"Invalid numeric value: {value!r}") from exc


def classify_symbol(symbol: str) -> str:
    s = symbol.upper().split(".", 1)[0]
    if s.startswith(("XAU", "XAG")):
        return "metals"
    if s.startswith(("EUR", "GBP", "USD")):
        return "forex"
    if s.startswith(("BTC", "ETH")):
        return "crypto"
    if s.startswith(("NIFTY", "BANKNIFTY", "FINNIFTY")):
        return "index_options"
    return "other"


def parse_mt5_datetime(value: Any) -> datetime:
    # MT5 export timestamps are naive UTC values in YYYY.MM.DD HH:MM:SS format.
    return datetime.strptime(str(value).strip(), "%Y.%m.%d %H:%M:%S").replace(tzinfo=UTC).astimezone(IST)


def parse_broker_date(value: Any) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognized broker trade date: {value!r}")


def read_mt5_file(path: Path, usd_inr: Decimal) -> list[dict[str, Any]]:
    trades = []
    with path.open("r", newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        required = {"Ticket", "Type", "Volume", "Symbol", "Close Time", "Commission", "Swap", "Profit"}
        if not reader.fieldnames or not required.issubset(set(reader.fieldnames)):
            return trades
        for row in reader:
            if (row.get("Type") or "").strip().lower() not in {"buy", "sell"}:
                continue
            close_dt = parse_mt5_datetime(row["Close Time"])
            symbol = (row.get("Symbol") or "").strip().upper().split(".", 1)[0]
            pnl_native = money(number(row.get("Profit")) + number(row.get("Commission")) + number(row.get("Swap")))
            pnl_inr = money(pnl_native * usd_inr)
            ticket = str(row.get("Ticket", "")).strip()
            if not ticket:
                continue
            trades.append({
                "trade_id": f"mt5-{ticket}", "source": "mt5", "symbol": symbol,
                "asset_class": classify_symbol(symbol), "close_date": close_dt.date().isoformat(),
                "close_time": close_dt.strftime("%H:%M:%S"), "quantity": str(number(row.get("Volume"))),
                "pnl_native": f"{pnl_native:.2f}", "currency": "USD", "pnl_inr": f"{pnl_inr:.2f}",
                "_close_dt": close_dt, "_pnl_native_dec": pnl_native, "_pnl_inr_dec": pnl_inr,
            })
    return trades


def find_header_row(ws) -> int | None:
    required = {"Order ID", "Symbol", "Trade Date", "Quantity", "Realized P&L"}
    for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        values = {str(v).strip() for v in row if v is not None}
        if required.issubset(values):
            return idx
    return None


def read_broker_file(path: Path) -> list[dict[str, Any]]:
    trades = []
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            header_row = find_header_row(ws)
            if header_row is None:
                continue
            headers = [str(v).strip() if v is not None else "" for v in next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))]
            positions = {name: i for i, name in enumerate(headers) if name}
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                def get(name):
                    i = positions[name]
                    return row[i] if i < len(row) else None
                order_id = get("Order ID")
                symbol_value = get("Symbol")
                if order_id is None or str(order_id).strip().lower() == "total" or not symbol_value:
                    continue
                symbol = str(symbol_value).strip().upper().split(".", 1)[0]
                trade_date = parse_broker_date(get("Trade Date"))
                pnl_native = money(get("Realized P&L"))
                trades.append({
                    "trade_id": f"in-{str(order_id).strip()}", "source": "broker_in", "symbol": symbol,
                    "asset_class": classify_symbol(symbol), "close_date": trade_date.isoformat(), "close_time": "",
                    "quantity": str(number(get("Quantity"))), "pnl_native": f"{pnl_native:.2f}",
                    "currency": "INR", "pnl_inr": f"{pnl_native:.2f}",
                    "_close_dt": datetime.combine(trade_date, time.min, tzinfo=IST),
                    "_pnl_native_dec": pnl_native, "_pnl_inr_dec": pnl_native,
                })
    finally:
        wb.close()
    return trades


def load_trades(data_dir: Path, usd_inr: Decimal) -> list[dict[str, Any]]:
    all_trades = []
    for path in sorted(data_dir.iterdir(), key=lambda p: p.name.lower()):
        suffix = path.suffix.lower()
        if suffix == ".csv":
            all_trades.extend(read_mt5_file(path, usd_inr))
        elif suffix == ".xlsx":
            all_trades.extend(read_broker_file(path))
    # Ticket/order ID is the stable unique key. Keep the first occurrence in sorted file order.
    unique = {}
    for trade in all_trades:
        unique.setdefault(trade["trade_id"], trade)
    return sorted(unique.values(), key=lambda t: (t["close_date"], t["close_time"], t["trade_id"]))


def public_trade(trade: dict[str, Any]) -> dict[str, str]:
    return {key: trade[key] for key in TRADE_COLUMNS}


def build_summary(trades: list[dict[str, Any]]) -> dict[str, Any]:
    total = len(trades)
    wins = sum(1 for t in trades if Decimal(t["pnl_inr"]) > 0)
    losses = sum(1 for t in trades if Decimal(t["pnl_inr"]) < 0)
    net = money(sum((Decimal(t["pnl_inr"]) for t in trades), Decimal("0")))
    assets: dict[str, list[dict[str, Any]]] = defaultdict(list)
    days: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for t in trades:
        assets[t["asset_class"]].append(t)
        days[t["close_date"]].append(t)
    by_asset = {}
    for asset in sorted(assets):
        group = assets[asset]
        by_asset[asset] = {"trades": len(group), "net_pnl_inr": float(money(sum((Decimal(t["pnl_inr"]) for t in group), Decimal("0"))))}
    daily = []
    cumulative = Decimal("0")
    for day in sorted(days):
        group = days[day]
        day_pnl = money(sum((Decimal(t["pnl_inr"]) for t in group), Decimal("0")))
        cumulative = money(cumulative + day_pnl)
        daily.append({"date": day, "trades": len(group), "net_pnl_inr": float(day_pnl), "cumulative_pnl_inr": float(cumulative)})
    return {"total_trades": total, "winning_trades": wins, "losing_trades": losses,
            "win_rate": round(wins / total, 4) if total else 0.0, "net_pnl_inr": float(net),
            "by_asset_class": by_asset, "daily": daily}


def find_violations(trades: list[dict[str, Any]], rules: list[dict[str, Any]]) -> list[dict[str, str]]:
    by_day: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for t in trades:
        by_day[t["close_date"]].append(t)
    violations = []
    for day in sorted(by_day):
        group = by_day[day]
        for rule in rules:
            rid, kind, limit = rule["id"], rule["type"], Decimal(str(rule["limit"]))
            detail = None
            if kind == "max_trades_per_day" and len(group) > limit:
                detail = f"{len(group)} trades (limit {rule['limit']})"
            elif kind == "max_daily_loss_inr":
                day_pnl = sum((Decimal(t["pnl_inr"]) for t in group), Decimal("0"))
                if day_pnl < -limit:
                    detail = f"daily P&L {money(day_pnl):.2f} INR (loss limit {rule['limit']})"
            elif kind == "max_lot_size":
                oversized = [t for t in group if t["source"] == "mt5" and Decimal(t["quantity"]) > limit]
                if oversized:
                    detail = f"{len(oversized)} MT5 trade(s) exceeded lot limit {rule['limit']}"
            elif kind == "stop_after_consecutive_losses":
                mt5 = sorted((t for t in group if t["source"] == "mt5"), key=lambda t: (t["close_time"], t["trade_id"]))
                streak = 0
                for t in mt5:
                    if streak >= int(limit):
                        detail = f"trade {t['trade_id']} closed after {streak} consecutive losses (limit {rule['limit']})"
                        break
                    if Decimal(t["pnl_native"]) < 0:
                        streak += 1
                    else:
                        streak = 0
            if detail is not None:
                violations.append({"date": day, "rule_id": rid, "detail": detail})
    return sorted(violations, key=lambda v: (v["date"], v["rule_id"]))


def make_report(summary: dict[str, Any], violations: list[dict[str, str]]) -> str:
    total = summary["total_trades"]
    net = summary["net_pnl_inr"]
    rate = summary["win_rate"] * 100
    if not total:
        opening = "No trades were found, so there is not enough activity to assess performance."
    else:
        direction = "positive" if net > 0 else "negative" if net < 0 else "flat"
        opening = f"You closed {total} trades with a {summary['win_rate']:.1%} win rate and {direction} net P&L of ₹{net:,.2f}."
    if violations:
        counts: dict[str, int] = defaultdict(int)
        for v in violations:
            counts[v["rule_id"]] += 1
        issues = ", ".join(f"{rid} ({count} day(s))" for rid, count in sorted(counts.items()))
        coaching = f"The rule checker found {len(violations)} violation(s): {issues}. Review those sessions and identify what triggered each breach before taking the next trade."
    else:
        coaching = "No configured rule violations were detected. Keep the same discipline and continue checking position size, daily limits and loss streaks."
    best_day = max(summary["daily"], key=lambda d: d["net_pnl_inr"], default=None)
    worst_day = min(summary["daily"], key=lambda d: d["net_pnl_inr"], default=None)
    context = ""
    if best_day and worst_day and best_day["date"] != worst_day["date"]:
        context = f"Best day: {best_day['date']} (₹{best_day['net_pnl_inr']:,.2f}); weakest day: {worst_day['date']} (₹{worst_day['net_pnl_inr']:,.2f})."
    advice = "Focus on repeatable setups rather than trying to recover losses quickly; record the reason for each entry and exit."
    paragraphs = ["# Weekly Trading Discipline Report", opening, context, coaching, advice]
    text = "\n\n".join(part for part in paragraphs if part)
    words = text.split()
    if len(words) > 200:
        text = " ".join(words[:200])
    return text + "\n"


def write_csv(path: Path, columns: list[str], rows: list[dict[str, Any]]) -> None:
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, lineterminator="\n")
        writer.writeheader()
        writer.writerows([{c: row.get(c, "") for c in columns} for row in rows])


def main() -> None:
    parser = argparse.ArgumentParser(description="TradeLens trading performance and discipline engine")
    parser.add_argument("--data", required=True, type=Path, help="Folder containing MT5 CSV and broker XLSX files")
    parser.add_argument("--rules", required=True, type=Path, help="Path to rules.json")
    parser.add_argument("--out", required=True, type=Path, help="Output folder")
    args = parser.parse_args()
    if not args.data.is_dir():
        parser.error(f"Data folder does not exist: {args.data}")
    config = json.loads(args.rules.read_text(encoding="utf-8"))
    usd_inr = number(config["usd_inr"])
    trades = load_trades(args.data, usd_inr)
    summary = build_summary(trades)
    violations = find_violations(trades, config.get("rules", []))
    args.out.mkdir(parents=True, exist_ok=True)
    write_csv(args.out / "trades.csv", TRADE_COLUMNS, [public_trade(t) for t in trades])
    (args.out / "summary.json").write_text(json.dumps(summary, indent=2, sort_keys=False) + "\n", encoding="utf-8")
    write_csv(args.out / "violations.csv", VIOLATION_COLUMNS, violations)
    (args.out / "report.md").write_text(make_report(summary, violations), encoding="utf-8")
    print(f"Processed {len(trades)} unique trades. Outputs written to {args.out}")

if __name__ == "__main__":
    main()
