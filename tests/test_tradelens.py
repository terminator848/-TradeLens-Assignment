from decimal import Decimal
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from run import classify_symbol, build_summary, find_violations, load_trades


def test_asset_classification_and_suffix():
    assert classify_symbol("XAUUSD.m") == "metals"
    assert classify_symbol("NIFTY26SEP25100CE") == "index_options"
    assert classify_symbol("ETHUSD.pro") == "crypto"
    assert classify_symbol("USDJPY") == "forex"


def test_ist_conversion_and_duplicate_removal():
    data = Path(__file__).resolve().parents[1] / "sample" / "data"
    trades = load_trades(data, Decimal("84.0"))
    ids = [t["trade_id"] for t in trades]
    assert len(ids) == len(set(ids))
    trade = next(t for t in trades if t["trade_id"] == "mt5-50059545")
    assert trade["close_date"] == "2026-09-09"
    assert trade["close_time"] == "01:01:38"
    assert trade["pnl_native"] == "-148.83"


def test_consecutive_loss_violation_checks_next_trade():
    base = {"source": "mt5", "close_date": "2026-01-01", "close_time": "", "pnl_native": "-1", "pnl_inr": "-84", "quantity": "1", "trade_id": "x"}
    trades = []
    for i, pnl in enumerate(("-1", "-2", "0")):
        trades.append({**base, "close_time": f"10:0{i}:00", "pnl_native": pnl, "trade_id": f"mt5-{i}"})
    rules = [{"id": "R3", "type": "stop_after_consecutive_losses", "limit": 2}]
    result = find_violations(trades, rules)
    assert [(v["date"], v["rule_id"]) for v in result] == [("2026-01-01", "R3")]


def test_summary_counts_and_equity_curve():
    trades = [
        {"asset_class": "metals", "close_date": "2026-01-01", "pnl_inr": "100.00"},
        {"asset_class": "metals", "close_date": "2026-01-01", "pnl_inr": "-40.00"},
        {"asset_class": "crypto", "close_date": "2026-01-02", "pnl_inr": "20.00"},
    ]
    result = build_summary(trades)
    assert result["total_trades"] == 3
    assert result["winning_trades"] == 2
    assert result["losing_trades"] == 1
    assert result["net_pnl_inr"] == 80.0
    assert result["daily"][-1]["cumulative_pnl_inr"] == 80.0
