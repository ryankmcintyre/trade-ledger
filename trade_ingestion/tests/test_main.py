from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import pytest

import main
from trade_ingestion.matcher import MatchResult
from trade_ingestion.models import CanonicalTrade, FidelityParseResult, RawEvent, ResolutionFailure
from trade_ingestion.writer import ConversionFailure, WriteResult


def test_run_pipeline_uses_broker_adapter_and_writer(monkeypatch: Any, tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    workbook_path.write_text("placeholder", encoding="utf-8")

    captured: dict[str, Any] = {}
    events = [
        RawEvent(
            lot_id="lot-1",
            broker="Fidelity",
            account="Fidelity",
            underlying="AAPL",
            symbol="AAPL",
            trade_date=datetime.date(2024, 1, 2),
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price=180.0,
            premium=180.0,
            quantity=1.0,
            fees=None,
            effect="OPEN",
        )
    ]
    trades = [
        CanonicalTrade(
            lot_id="lot-1",
            trade_id="",
            underlying="AAPL",
            symbol="AAPL",
            open_date=datetime.date(2024, 1, 2),
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price_open=180.0,
            premium=180.0,
            quantity=1.0,
            fees=None,
            exit_price=None,
            close_date=None,
            account="Fidelity",
            stock="AAPL",
        )
    ]

    def fake_adapter(content: str, symbol_prompt: Any = None, account: str | None = None) -> FidelityParseResult:
        captured["content"] = content
        captured["symbol_prompt"] = symbol_prompt
        captured["account"] = account
        return FidelityParseResult(events=events, symbol_failures=[])

    def fake_match_trades(input_events: list[RawEvent], existing_lot_ids: set[str] | None = None) -> MatchResult:
        captured["events"] = input_events
        return MatchResult(trades=trades, skipped_duplicates=0, open_positions=1)

    def fake_write_trades(
        path: Path,
        table_name: str,
        input_trades: list[CanonicalTrade],
        ticker_prompt: Any = None,
        require_lot_id: bool = False,
    ) -> WriteResult:
        captured["write_path"] = path
        captured["table_name"] = table_name
        captured["trades"] = input_trades
        captured["ticker_prompt"] = ticker_prompt
        captured["require_lot_id"] = require_lot_id
        return WriteResult(rows_written=len(input_trades), failed_conversions=[])

    monkeypatch.setitem(main.ADAPTERS, "fake", fake_adapter)
    monkeypatch.setattr(main, "match_trades_with_summary", fake_match_trades)
    monkeypatch.setattr(main, "write_trades_detailed", fake_write_trades)

    result = main.run_pipeline(
        broker="fake", csv_path=csv_path, workbook_path=workbook_path, table_name="Trades"
    )

    assert result == main.PipelineResult(rows_ingested=1, rows_skipped=0, open_positions=1)
    assert captured["content"] == "example"
    assert captured["events"] == events
    assert captured["write_path"] == workbook_path
    assert captured["table_name"] == "Trades"
    assert captured["trades"] == trades
    assert captured["ticker_prompt"] is None
    assert captured["account"] == "fake"


def test_run_pipeline_skips_ignored_tickers(monkeypatch: Any, tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    workbook_path.write_text("placeholder", encoding="utf-8")

    captured: dict[str, Any] = {}
    events = [
        RawEvent(
            lot_id="ignored",
            broker="Fidelity",
            account="Fidelity",
            underlying="FSKAX",
            symbol="FSKAX",
            trade_date=datetime.date(2024, 1, 2),
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price=10.0,
            premium=10.0,
            quantity=1.0,
            fees=None,
            effect="OPEN",
        ),
        RawEvent(
            lot_id="kept",
            broker="Fidelity",
            account="Fidelity",
            underlying="AAPL",
            symbol="AAPL",
            trade_date=datetime.date(2024, 1, 3),
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price=180.0,
            premium=180.0,
            quantity=1.0,
            fees=None,
            effect="OPEN",
        ),
    ]

    def fake_adapter(content: str, symbol_prompt: Any = None, account: str | None = None) -> FidelityParseResult:
        return FidelityParseResult(events=events, symbol_failures=[])

    def fake_match_trades(input_events: list[RawEvent], existing_lot_ids: set[str] | None = None) -> MatchResult:
        captured["events"] = input_events
        return MatchResult(trades=[CanonicalTrade(
            lot_id="kept",
            trade_id="",
            underlying="AAPL",
            symbol="AAPL",
            open_date=datetime.date(2024, 1, 3),
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price_open=180.0,
            premium=180.0,
            quantity=1.0,
            fees=None,
            exit_price=None,
            close_date=None,
            account="Fidelity",
            stock="AAPL",
        )], skipped_duplicates=0, open_positions=0)

    def fake_write_trades(
        path: Path,
        table_name: str,
        input_trades: list[CanonicalTrade],
        ticker_prompt: Any = None,
        require_lot_id: bool = False,
    ) -> WriteResult:
        return WriteResult(rows_written=len(input_trades), failed_conversions=[])

    monkeypatch.setitem(main.ADAPTERS, "fake", fake_adapter)
    monkeypatch.setattr(main, "match_trades_with_summary", fake_match_trades)
    monkeypatch.setattr(main, "write_trades_detailed", fake_write_trades)

    result = main.run_pipeline(
        broker="fake", csv_path=csv_path, workbook_path=workbook_path, table_name="Trades"
    )

    assert [event.underlying for event in captured["events"]] == ["AAPL"]
    assert result.rows_skipped == 1
    assert result.rows_ingested == 1


def test_run_pipeline_rejects_unsupported_broker(tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    workbook_path.write_text("placeholder", encoding="utf-8")

    with pytest.raises(ValueError, match="Unsupported broker"):
        main.run_pipeline(
            broker="unknown", csv_path=csv_path, workbook_path=workbook_path, table_name="Trades"
        )


def test_schwab_adapter_is_registered() -> None:
    assert "schwab" in main.ADAPTERS


def test_run_pipeline_defaults_schwab_account_label(
    monkeypatch: Any, tmp_path: Path
) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    captured: dict[str, Any] = {}

    def fake_adapter(
        content: str, symbol_prompt: Any = None, account: str | None = None
    ) -> FidelityParseResult:
        captured["account"] = account
        return FidelityParseResult(events=[])

    monkeypatch.setitem(main.ADAPTERS, "schwab", fake_adapter)
    monkeypatch.setattr(
        main,
        "match_trades_with_summary",
        lambda _events: MatchResult(trades=[], skipped_duplicates=0, open_positions=0),
    )
    monkeypatch.setattr(
        main,
        "write_trades_detailed",
        lambda *_args, **_kwargs: WriteResult(rows_written=0, failed_conversions=[]),
    )

    main.run_pipeline(
        broker="SCHWAB",
        csv_path=csv_path,
        workbook_path=workbook_path,
        table_name="Trades",
    )

    assert captured["account"] == "Schwab"


def test_run_pipeline_uses_explicit_account_when_provided(monkeypatch: Any, tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    workbook_path.write_text("placeholder", encoding="utf-8")
    captured: dict[str, Any] = {}

    def fake_adapter(content: str, symbol_prompt: Any = None, account: str | None = None) -> FidelityParseResult:
        captured["account"] = account
        return FidelityParseResult(events=[], symbol_failures=[])

    def fake_match_trades(input_events: list[RawEvent], existing_lot_ids: set[str] | None = None) -> MatchResult:
        return MatchResult(trades=[], skipped_duplicates=0, open_positions=0)

    def fake_write_trades(
        path: Path,
        table_name: str,
        input_trades: list[CanonicalTrade],
        ticker_prompt: Any = None,
        require_lot_id: bool = False,
    ) -> WriteResult:
        return WriteResult(rows_written=0, failed_conversions=[])

    monkeypatch.setitem(main.ADAPTERS, "fake", fake_adapter)
    monkeypatch.setattr(main, "match_trades_with_summary", fake_match_trades)
    monkeypatch.setattr(main, "write_trades_detailed", fake_write_trades)

    main.run_pipeline(
        broker="fake",
        csv_path=csv_path,
        workbook_path=workbook_path,
        table_name="Trades",
        account="Roth IRA",
    )

    assert captured["account"] == "Roth IRA"


def test_run_pipeline_defaults_account_to_broker_when_omitted(monkeypatch: Any, tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    workbook_path.write_text("placeholder", encoding="utf-8")
    captured: dict[str, Any] = {}

    def fake_adapter(content: str, symbol_prompt: Any = None, account: str | None = None) -> FidelityParseResult:
        captured["account"] = account
        return FidelityParseResult(events=[], symbol_failures=[])

    def fake_match_trades(input_events: list[RawEvent], existing_lot_ids: set[str] | None = None) -> MatchResult:
        return MatchResult(trades=[], skipped_duplicates=0, open_positions=0)

    def fake_write_trades(
        path: Path,
        table_name: str,
        input_trades: list[CanonicalTrade],
        ticker_prompt: Any = None,
        require_lot_id: bool = False,
    ) -> WriteResult:
        return WriteResult(rows_written=0, failed_conversions=[])

    monkeypatch.setitem(main.ADAPTERS, "fake", fake_adapter)
    monkeypatch.setattr(main, "match_trades_with_summary", fake_match_trades)
    monkeypatch.setattr(main, "write_trades_detailed", fake_write_trades)

    main.run_pipeline(
        broker="fake", csv_path=csv_path, workbook_path=workbook_path, table_name="Trades"
    )

    assert captured["account"] == "fake"


def test_main_parses_cli_arguments(monkeypatch: Any, capsys: pytest.CaptureFixture[str], tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        assert broker == "fidelity"
        assert csv_path == tmp_path / "input.csv"
        assert workbook_path == tmp_path / "ledger.xlsx"
        assert table_name == "Trades"
        assert account is None
        assert ticker_prompt is None
        assert symbol_prompt is None
        return main.PipelineResult(rows_ingested=3, rows_skipped=2, open_positions=1)

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)
    monkeypatch.setattr(main, "_stdin_is_interactive", lambda: False)

    exit_code = main.main(
        ["fidelity", str(csv_path), "--workbook", str(workbook_path), "--table", "Trades"]
    )

    assert exit_code == 0
    assert capsys.readouterr().out.strip() == (
        f"Ingested 3 trade rows to {workbook_path} [Trades]; "
        "skipped 2 ignored or duplicate rows; "
        "left 1 open position unmatched"
    )


def test_main_passes_explicit_account_argument(monkeypatch: Any, tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    captured: dict[str, Any] = {}

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        captured["account"] = account
        return main.PipelineResult(rows_ingested=1, rows_skipped=0, open_positions=0)

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)
    monkeypatch.setattr(main, "_stdin_is_interactive", lambda: False)

    exit_code = main.main(
        [
            "fidelity",
            str(csv_path),
            "--workbook",
            str(workbook_path),
            "--table",
            "Trades",
            "--account",
            "Roth IRA",
        ]
    )

    assert exit_code == 0
    assert captured["account"] == "Roth IRA"


def test_main_requires_table_argument(tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"

    with pytest.raises(SystemExit):
        main.main(["fidelity", str(csv_path), "--workbook", str(workbook_path)])


def test_main_rejects_unsupported_sheet_flag(tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"

    with pytest.raises(SystemExit):
        main.main(["fidelity", str(csv_path), "--workbook", str(workbook_path), "--sheet", "Trades"])


def test_main_skips_prompt_when_no_prompt_flag_is_set(
    monkeypatch: Any, tmp_path: Path
) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    captured: dict[str, Any] = {}

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        captured["ticker_prompt"] = ticker_prompt
        captured["symbol_prompt"] = symbol_prompt
        return main.PipelineResult(rows_ingested=1, rows_skipped=0, open_positions=1)

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)
    monkeypatch.setattr(main, "_stdin_is_interactive", lambda: True)

    exit_code = main.main(
        ["fidelity", str(csv_path), "--workbook", str(workbook_path), "--table", "Trades", "--no-prompt"]
    )

    assert exit_code == 0
    assert captured["ticker_prompt"] is None
    assert captured["symbol_prompt"] is None


def test_main_enables_prompt_when_stdin_is_interactive(
    monkeypatch: Any, tmp_path: Path
) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    captured: dict[str, Any] = {}

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        captured["ticker_prompt"] = ticker_prompt
        captured["symbol_prompt"] = symbol_prompt
        return main.PipelineResult(rows_ingested=1, rows_skipped=0, open_positions=1)

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)
    monkeypatch.setattr(main, "_stdin_is_interactive", lambda: True)

    exit_code = main.main(["fidelity", str(csv_path), "--workbook", str(workbook_path), "--table", "Trades"])

    assert exit_code == 0
    assert captured["ticker_prompt"] is main._prompt_for_replacement_ticker
    assert captured["symbol_prompt"] is main._prompt_for_replacement_symbol


def test_main_reports_conversion_failure_details(monkeypatch: Any, capsys: pytest.CaptureFixture[str], tmp_path: Path) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        return main.PipelineResult(
            rows_ingested=1,
            rows_skipped=0,
            open_positions=0,
            failed_conversions=["SPXW"],
            conversion_failures=[
                ConversionFailure(
                    trade=CanonicalTrade(
                        lot_id="lot-1",
                        trade_id="",
                        underlying="SPXW",
                        symbol="SPXW",
                        open_date=datetime.date(2024, 1, 2),
                        exp_date=None,
                        call_or_put=None,
                        side="C",
                        strike=None,
                        stock_price_open=10.0,
                        premium=1.0,
                        quantity=1.0,
                        fees=None,
                        exit_price=None,
                        close_date=None,
                        account="Fidelity",
                        stock="SPXW",
                    ),
                    input_ticker="SPXW",
                    attempted_ticker="SPY",
                    error="The stock symbol could not be resolved",
                )
            ],
        )

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)

    exit_code = main.main(["fidelity", str(csv_path), "--workbook", str(workbook_path), "--table", "Trades"])

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Warning:" in output
    assert "Conversion failed for record" in output
    assert "SPXW" in output


def test_main_reports_symbol_parse_failure_details(
    monkeypatch: Any, capsys: pytest.CaptureFixture[str], tmp_path: Path
) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"

    def fake_run_pipeline(
        *,
        broker: str,
        csv_path: Path,
        workbook_path: Path,
        table_name: str,
        account: str | None = None,
        ticker_prompt: Any = None,
        symbol_prompt: Any = None,
    ) -> main.PipelineResult:
        return main.PipelineResult(
            rows_ingested=0,
            rows_skipped=0,
            open_positions=0,
            symbol_failures=[
                ResolutionFailure(
                    context_label="2027-01-15 Buy to Open HON2270115C250",
                    input_value="HON2270115C250",
                    attempted_value="HON2270115C250",
                    error="Unsupported Fidelity option symbol format: HON2270115C250",
                )
            ],
        )

    monkeypatch.setattr(main, "run_pipeline", fake_run_pipeline)

    exit_code = main.main(["fidelity", str(csv_path), "--workbook", str(workbook_path), "--table", "Trades"])

    assert exit_code == 0
    output = capsys.readouterr().out
    assert "Warning:" in output
    assert "Symbol parse failed for record" in output
    assert "HON2270115C250" in output


def test_main_reports_schwab_parse_warnings(
    monkeypatch: Any, capsys: pytest.CaptureFixture[str], tmp_path: Path
) -> None:
    monkeypatch.setattr(
        main,
        "run_pipeline",
        lambda **_kwargs: main.PipelineResult(
            rows_ingested=1,
            rows_skipped=0,
            open_positions=1,
            parse_warnings=[
                "Cash Balance TRD row 8 had no unambiguous Account Trade History fill"
            ],
        ),
    )

    assert main.main(
        [
            "schwab",
            str(tmp_path / "statement.csv"),
            "--workbook",
            str(tmp_path / "ledger.xlsx"),
            "--table",
            "Trades",
        ]
    ) == 0
    assert "no unambiguous Account Trade History fill" in capsys.readouterr().out


def test_run_pipeline_explicitly_requires_lot_id_for_schwab(
    monkeypatch: Any, tmp_path: Path
) -> None:
    csv_path = tmp_path / "input.csv"
    workbook_path = tmp_path / "ledger.xlsx"
    csv_path.write_text("example", encoding="utf-8")
    captured: dict[str, Any] = {}

    def fake_adapter(
        content: str, symbol_prompt: Any = None, account: str | None = None
    ) -> FidelityParseResult:
        return FidelityParseResult(events=[])

    def fake_writer(
        path: Path,
        table_name: str,
        trades: list[CanonicalTrade],
        ticker_prompt: Any = None,
        require_lot_id: bool = False,
    ) -> WriteResult:
        captured["require_lot_id"] = require_lot_id
        return WriteResult(rows_written=0, failed_conversions=[], review_warnings=[
            "Historical blank Lot ID candidates are ambiguous; record needs review"
        ])

    monkeypatch.setitem(main.ADAPTERS, "schwab", fake_adapter)
    monkeypatch.setattr(
        main,
        "match_trades_with_summary",
        lambda _events: MatchResult(trades=[], skipped_duplicates=0, open_positions=0),
    )
    monkeypatch.setattr(main, "write_trades_detailed", fake_writer)

    result = main.run_pipeline(
        broker="schwab",
        csv_path=csv_path,
        workbook_path=workbook_path,
        table_name="Trades",
    )

    assert captured["require_lot_id"] is True
    assert result.parse_warnings == [
        "Historical blank Lot ID candidates are ambiguous; record needs review"
    ]
