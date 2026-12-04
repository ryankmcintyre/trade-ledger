from __future__ import annotations

from datetime import date, datetime

import pytest

from trade_ingestion.adapters.schwab import SchwabParseError, parse_schwab_csv_detailed
from trade_ingestion.matcher import match_trades_with_summary


def _statement(trades: str, cash: str = "") -> str:
    cash_rows = cash or (
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
    )
    return (
        "\ufeffAccount Statement\n"
        "Account Trade History\n"
        "Exec Time,Side,Qty,Pos Effect,Symbol,Exp,Strike,Type,Price,Net Price,Order #\n"
        f"{trades}"
        "\nCash Balance\n"
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        f"{cash_rows.splitlines()[1:] and chr(10).join(cash_rows.splitlines()[1:])}\n"
    )


def test_schwab_parses_authoritative_fills_and_correlated_fees() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n"
            "01/03/2024 10:01:45,SELL,100,TO CLOSE,AAPL,,,,102.00,999.00,O-2\n",
            "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
            "01/02/2024,10:00:01,TRD,R-1,BOT +100 AAPL @100.00,-0.25,-0.75,-10000.00,\n"
            "01/03/2024,10:01:02,TRD,R-2,SOLD -100 AAPL @102.00,-0.25,-0.75,10200.00,\n",
        ),
        account="Roth",
    )

    assert result.warnings == []
    assert [event.effect for event in result.events] == ["OPEN", "CLOSE"]
    assert all(event.side == "C" for event in result.events)
    assert [event.quantity for event in result.events] == [1.0, 1.0]
    assert [event.fees for event in result.events] == [1.0, 1.0]
    assert {event.account for event in result.events} == {"Roth"}

    trade = match_trades_with_summary(result.events).trades[0]
    assert trade.premium == 100.0
    assert trade.exit_price == 102.0
    assert trade.fees == pytest.approx(2.0)


def test_schwab_normalizes_structured_options_and_short_positions() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "01/19/2024 14:01:02,SELL,2,TO OPEN,SPY,01/26/2024,480,PUT,1.25,9.99,O-1\n"
            "01/19/2024 14:02:03,BUY,1,TO CLOSE,SPY,01/26/2024,480,PUT,0.75,9.99,O-2\n",
            "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
            "01/19/2024,14:01:03,TRD,R-1,SOLD -2 SPY 01/26/2024 480 PUT @1.25,-0.10,-1.30,250.00,\n"
            "01/19/2024,14:02:04,TRD,R-2,BOT +1 SPY 01/26/2024 480 PUT @0.75,-0.05,-0.65,-75.00,\n",
        )
    )

    assert result.warnings == []
    assert result.events[0].symbol == "SPY 240126P00480000"
    assert result.events[0].call_or_put == "Put"
    assert result.events[0].strike == 480.0
    assert [event.side for event in result.events] == ["S", "S"]
    trades = match_trades_with_summary(result.events).trades
    assert sorted(trade.quantity for trade in trades) == [1.0, 1.0]
    assert sum(trade.fees or 0.0 for trade in trades) == pytest.approx(2.1)


def test_schwab_preserves_identical_fills_and_stable_account_scoped_ids() -> None:
    one_fill = (
        "06/01/2024 09:31:01,BUY,1,TO OPEN,QQQ,06/07/2024,450,CALL,2.10,99,O-1\n"
    )
    content = _statement(one_fill + one_fill)

    events = parse_schwab_csv_detailed(content, account="IRA-1").events
    other_account = parse_schwab_csv_detailed(content, account="IRA-2").events

    assert len(events) == 2
    assert len({event.lot_id for event in events}) == 2
    assert {event.lot_id for event in events} == {
        event.lot_id
        for event in parse_schwab_csv_detailed(content, account="IRA-1").events
    }
    assert {event.lot_id for event in events}.isdisjoint(
        {event.lot_id for event in other_account}
    )
    assert len(match_trades_with_summary(events).trades) == 2


def test_schwab_same_day_close_reopen_uses_execution_time() -> None:
    events = parse_schwab_csv_detailed(
        _statement(
            "08/01/2024 11:00:00,BUY,100,TO OPEN,MSFT,,,,400.00,0,O-1\n"
            "08/01/2024 12:00:00,SELL,100,TO CLOSE,MSFT,,,,405.00,0,O-2\n"
            "08/01/2024 13:00:00,BUY,100,TO OPEN,MSFT,,,,406.00,0,O-3\n"
        )
    ).events

    trades = match_trades_with_summary(list(reversed(events))).trades

    assert len(trades) == 2
    closed = next(trade for trade in trades if trade.close_date is not None)
    opened = next(trade for trade in trades if trade.close_date is None)
    assert closed.premium == 400.0
    assert closed.exit_price == 405.0
    assert opened.premium == 406.0
    assert opened.open_date == date(2024, 8, 1)


def test_schwab_reports_unmatched_and_nonadditive_cash_fees() -> None:
    content = _statement(
        "07/01/2024 10:00:00,BUY,100,TO OPEN,AAPL,,,,200.00,0,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "07/01/2024,10:00:01,TRD,R-1,BOT +100 AAPL @200.00,-0.10,-0.20,-20000.00,10000.00\n"
        "07/01/2024,10:01:00,TRD,R-2,BOT +100 MSFT @400.00,-0.10,-0.20,-40000.00,30000.00\n",
    )

    result = parse_schwab_csv_detailed(content)

    assert result.events[0].fees == pytest.approx(0.3)
    assert any("balance delta" in warning for warning in result.warnings)
    assert any("could not be reconciled" in warning for warning in result.warnings)


def test_schwab_uses_ath_price_and_second_level_time_for_identity() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "02/01/2024 09:30:15,BUY,100,TO OPEN,AMD,,,,150.00,151.25,O-1\n"
        )
    )

    event = result.events[0]
    assert event.premium == 150.0
    assert event.execution_time == datetime(2024, 2, 1, 9, 30, 15)
    assert event.execution_order is not None


def test_schwab_identity_is_not_changed_by_correlated_cash_timestamp() -> None:
    trade = (
        "02/01/2024 09:30:00,BUY,100,TO OPEN,AMD,,,,150.00,151.25,O-1\n"
    )
    without_cash = parse_schwab_csv_detailed(_statement(trade)).events[0]
    with_cash = parse_schwab_csv_detailed(
        _statement(
            trade,
            "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
            "02/01/2024,09:30:59,TRD,R-1,BOT +100 AMD @150.00,0.25,0.75,-15001.00,0\n",
        )
    ).events[0]

    assert with_cash.execution_time == without_cash.execution_time
    assert with_cash.lot_id == without_cash.lot_id


def test_schwab_fails_with_section_and_row_context_for_bad_trade() -> None:
    with pytest.raises(SchwabParseError, match=r"Account Trade History row 4"):
        parse_schwab_csv_detailed(
            _statement(
                "02/01/2024 09:30:15,BUY,not-a-number,TO OPEN,AMD,,,,150.00,151.25,O-1\n"
            )
        )


def test_schwab_ignores_non_trade_cash_rows_and_validates_headers() -> None:
    content = _statement(
        "02/01/2024 09:30:15,BUY,100,TO OPEN,AMD,,,,150.00,151.25,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "02/01/2024,09:30:15,DIV,R-1,DIVIDEND,0,0,2.00,0\n",
    )
    assert parse_schwab_csv_detailed(content).warnings == []

    with pytest.raises(SchwabParseError, match="Missing required Schwab field"):
        parse_schwab_csv_detailed(
            "Account Trade History\n"
            "Exec Time,Side,Qty,Symbol,Price\n"
            "01/01/2024 10:00:00,BUY,1,AAPL,10\n"
            "Cash Balance\n"
            "Date,Type,Description\n"
        )


def test_schwab_ignores_out_of_scope_lifecycle_rows_with_warning() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "02/01/2024 09:30:15,BUY,1,TO OPEN,AAPL,02/16/2024,190,CALL,1.00,1.00,O-1\n"
            "02/16/2024 16:15:00,SELL,1,EXPIRED,AAPL,02/16/2024,190,CALL,0.00,0.00,O-2\n"
        )
    )

    assert len(result.events) == 1
    assert result.events[0].effect == "OPEN"
    assert any("manual reconciliation" in warning for warning in result.warnings)


def test_schwab_parses_padded_section_layout_and_dd_mon_yy_options() -> None:
    content = (
        ",Account Statement,,,,\n"
        ",Account Trade History,,,,,,,,,,,\n"
        ",Exec Time,,Side,,Qty,,Pos Effect,,Symbol,,Exp,,Strike,,Type,,Price,,Net Price,,\n"
        ",19-Jan-24 10:00,,BUY,,1,,TO OPEN,,SPY,,26-Jan-24,,480,,CALL,,1.25,,9.99,,\n"
        "\n"
        ",Cash Balance,,,,,,,,\n"
        ",Date,,Time,,Type,,Description,,Misc Fees,,Commissions & Fees,,Amount,,Balance,,\n"
    )

    result = parse_schwab_csv_detailed(content)

    assert len(result.events) == 1
    assert result.events[0].symbol == "SPY 240126C00480000"
    assert result.events[0].exp_date == date(2024, 1, 26)
    assert result.events[0].trade_date == date(2024, 1, 19)


def test_schwab_accepts_gross_amount_and_negative_additive_fee_columns() -> None:
    content = _statement(
        "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "01/02/2024,10:00:01,TRD,R-1,BOT +100 AAPL @100.00,-0.25,-0.75,-10000.00,9000.00\n"
        "01/02/2024,09:00:00,BAL,B-1,OPENING BALANCE,0,0,0,19001.00\n",
    )

    result = parse_schwab_csv_detailed(content)

    assert result.warnings == []
    assert result.events[0].fees == 1.0


def test_schwab_uses_unambiguous_cash_seconds_for_same_minute_ordering() -> None:
    content = _statement(
        # Account Trade History is newest-first and has minute precision.
        "05/01/2024 10:00,BUY,100,TO OPEN,MSFT,,,,406.00,0,REOPEN\n"
        "05/01/2024 10:00,SELL,100,TO CLOSE,MSFT,,,,405.00,0,CLOSE\n"
        "05/01/2024 09:59,BUY,100,TO OPEN,MSFT,,,,400.00,0,OPEN\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "05/01/2024,10:00:55,TRD,R-1,BOT +100 MSFT @406.00,0,0,-40600.00,\n"
        "05/01/2024,10:00:05,TRD,R-2,SOLD -100 MSFT @405.00,0,0,40500.00,\n",
    )

    result = parse_schwab_csv_detailed(content)
    trades = match_trades_with_summary(list(reversed(result.events))).trades
    ordered_times = [event.execution_time for event in result.events]

    assert result.warnings == []
    assert ordered_times[:2] == [datetime(2024, 5, 1, 10, 0, 55), datetime(2024, 5, 1, 10, 0, 5)]
    closed = next(trade for trade in trades if trade.close_date is not None)
    reopened = next(trade for trade in trades if trade.premium == 406.0)
    assert closed.premium == 400.0
    assert reopened.close_date is None
    assert all("10:00:" not in event.lot_id for event in result.events)


def test_schwab_preserves_authoritative_trade_history_seconds() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "05/01/2024 10:00:05,BUY,100,TO OPEN,MSFT,,,,406.00,0,OPEN\n",
            "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
            "05/01/2024,10:00:55,TRD,R-1,BOT +100 MSFT @406.00,0,0,-40600.00,\n",
        )
    )

    assert result.events[0].execution_time == datetime(2024, 5, 1, 10, 0, 5)


def test_schwab_stops_account_trade_history_at_equities_section() -> None:
    content = (
        "Account Trade History\n"
        "Exec Time,Side,Qty,Pos Effect,Symbol,Exp,Strike,Type,Price,Net Price,Order #\n"
        "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n"
        "Equities\n"
        "SYMBOL,DESCRIPTION,QUANTITY,PRICE\n"
        "AAPL,APPLE INC,100,100\n"
        "Cash Balance\n"
        "Date,Time,Type,Description\n"
    )

    result = parse_schwab_csv_detailed(content)

    assert len(result.events) == 1
    assert result.events[0].symbol == "AAPL"


def test_schwab_stops_at_structurally_detected_statement_section() -> None:
    content = (
        "Account Trade History\n"
        "Exec Time,Side,Qty,Pos Effect,Symbol,Exp,Strike,Type,Price,Net Price,Order #\n"
        "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n"
        "Order History\n"
        "TIME,ORDER ID,STATUS\n"
        "10:00,O-1,FILLED\n"
        "Cash Balance\n"
        "Date,Time,Type,Description\n"
    )

    result = parse_schwab_csv_detailed(content)

    assert len(result.events) == 1
    assert result.events[0].symbol == "AAPL"


def test_schwab_parses_weeklys_contract_from_cash_description() -> None:
    content = _statement(
        "01/02/2024 10:00:45,BUY,1,TO OPEN,SPX,01/05/2024,4750,CALL,2.00,9,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "01/02/2024,10:00:46,TRD,R-1,BOT +1 SPX (Weeklys) 05 JAN 24 4750 CALL @2.00,-0.10,-0.20,-200.00,\n",
    )

    result = parse_schwab_csv_detailed(content)

    assert result.warnings == []
    assert result.events[0].fees == pytest.approx(0.3)


def test_schwab_parses_weeklys_after_multiplier() -> None:
    content = _statement(
        "01/02/2024 10:00:45,BUY,1,TO OPEN,SPX,01/05/2024,4750,CALL,2.00,9,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "01/02/2024,10:00:46,TRD,R-1,BOT +1 SPX 100 (Weeklys) 05 JAN 24 4750 CALL @2.00,-0.10,-0.20,-200.00,\n",
    )

    result = parse_schwab_csv_detailed(content)

    assert result.warnings == []
    assert result.events[0].fees == pytest.approx(0.3)


def test_schwab_accepts_blank_fee_cells_from_oldest_first_balance_delta() -> None:
    content = _statement(
        "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "01/02/2024,09:00:00,BAL,B-1,OPENING BALANCE,,,0,20000.00\n"
        "01/02/2024,10:00:46,TRD,R-1,BOT +100 AAPL @100.00,,,,-10000.00\n",
    )
    # Blank fee and gross amount cells remain valid when the row's Balance is
    # confirmed by the immediately preceding balance. Use the explicit fields
    # below to model a zero-fee debit.
    content = content.replace(",,,,-10000.00\n", ",,,-10000.00,10000.00\n")

    result = parse_schwab_csv_detailed(content)

    assert result.warnings == []
    assert result.events[0].fees == 0.0


def test_schwab_does_not_skip_previous_cash_row_without_balance() -> None:
    content = _statement(
        "01/02/2024 10:00:45,BUY,100,TO OPEN,AAPL,,,,100.00,999.00,O-1\n",
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
        "01/02/2024,09:00:00,BAL,B-1,OPENING BALANCE,0,0,0,20000.00\n"
        "01/02/2024,09:30:00,ADJ,A-1,INTERVENING ACTIVITY,0,0,-100.00,\n"
        "01/02/2024,10:00:46,TRD,R-1,BOT +100 AAPL @100.00,,,-10000.00,9900.00\n",
    )

    result = parse_schwab_csv_detailed(content)

    assert result.events[0].fees is None
    assert any("without a balance check" in warning for warning in result.warnings)


def test_schwab_cash_fee_matches_exact_option_contract_once() -> None:
    result = parse_schwab_csv_detailed(
        _statement(
            "05/01/2024 10:00:00,BUY,1,TO OPEN,SPY,05/17/2024,50,CALL,2.00,9,O-50\n"
            "05/01/2024 10:00:00,BUY,1,TO OPEN,SPY,05/17/2024,150,CALL,2.00,9,O-150\n",
            "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount,Balance\n"
            "05/01/2024,10:00:01,TRD,R-1,BOT +1 SPY 17 MAY 24 150 CALL @2.00,-0.10,-0.20,-200.00,\n",
        )
    )

    events = {event.strike: event for event in result.events}
    assert events[150.0].fees == pytest.approx(0.3)
    assert events[50.0].fees is None
    assert any("no unambiguous Cash Balance fee" in warning for warning in result.warnings)


@pytest.mark.parametrize(
    ("type_value", "expiration", "strike"),
    [("CALL", "", "150"), ("OPTION", "17-May-24", ""), ("FUTURE", "", "")],
)
def test_schwab_rejects_incomplete_options_and_unsupported_instruments(
    type_value: str, expiration: str, strike: str
) -> None:
    row = (
        f"05/01/2024 10:00:00,BUY,1,TO OPEN,SPY,{expiration},{strike},"
        f"{type_value},2.00,9,O-1\n"
    )

    with pytest.raises(SchwabParseError, match=r"option row|unsupported instrument"):
        parse_schwab_csv_detailed(_statement(row))
