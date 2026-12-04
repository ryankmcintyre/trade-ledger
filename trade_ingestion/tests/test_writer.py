from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any

import pytest

from constants import STOCK_SYMBOL_COLUMN, STOCKS_SERVICE_ID, TABLE_NAME
from main import run_pipeline
import trade_ingestion.writer as writer
from trade_ingestion.adapters.fidelity import parse_fidelity_csv_detailed
from trade_ingestion.adapters.schwab import parse_schwab_csv_detailed
from trade_ingestion.matcher import match_trades
from trade_ingestion.models import CanonicalTrade

try:  # pragma: no cover - pywin32 is only importable on Windows
    import pywintypes
except ImportError:  # pragma: no cover - non-Windows/no-pywin32 environments

    class _FakeComError(Exception):
        """Stand-in for pywintypes.com_error when pywin32 isn't installed."""

    class _FakePywintypes:
        com_error = _FakeComError

    pywintypes = _FakePywintypes()  # type: ignore[assignment]

SHEET_NAME = "Trades"


class FakeCell:
    def __init__(self, row: "FakeRowRange", column_index: int) -> None:
        self._row = row
        self._column_index = column_index

    @property
    def Value(self) -> Any:
        return self._row.values.get(self._column_index)

    @Value.setter
    def Value(self, value: Any) -> None:
        self._row.values[self._column_index] = value


class FakeCellApi:
    """Stand-in for the COM Range behind an xlwings cell.

    Simulates Excel's Stocks linked data type conversion: on success the workbook's
    _FV formula in "Stock Symbol" resolves to the ticker; on failure it stays blank
    (or an error string), which is what the writer verifies against.
    """

    def __init__(self, sheet: "FakeSheet", row: "FakeRowRange", column_index: int) -> None:
        self._sheet = sheet
        self._row = row
        self._column_index = column_index

    def ConvertToLinkedDataType(self, ServiceID: int, LanguageCulture: str) -> None:
        self._sheet.conversion_calls.append((self._row.Row, self._column_index, ServiceID, LanguageCulture))
        if self._sheet.conversion_error is not None:
            raise self._sheet.conversion_error
        ticker = self._row.values.get(self._column_index)
        resolved = self._sheet.stock_resolver(str(ticker) if ticker is not None else "")
        symbol_index = self._sheet.symbol_column_index()
        if symbol_index is not None:
            self._row.values[symbol_index] = resolved


class FakeXlwingsCell:
    def __init__(self, row: "FakeRowRange", column_index: int, sheet: "FakeSheet | None" = None) -> None:
        self._row = row
        self._column_index = column_index
        self._sheet = sheet

    @property
    def api(self) -> FakeCellApi:
        assert self._sheet is not None
        return FakeCellApi(self._sheet, self._row, self._column_index)

    @property
    def value(self) -> Any:
        return self._row.values.get(self._column_index)

    @value.setter
    def value(self, value: Any) -> None:
        self._row.values[self._column_index] = value
        if self._row.table.DataBodyRange.Value is not None:
            data_rows = self._row.table.DataBodyRange.Value
            if isinstance(data_rows, list) and self._row.Row >= 2:
                row_index = self._row.Row - 2
                if row_index < len(data_rows):
                    row_values = data_rows[row_index]
                    if isinstance(row_values, list):
                        row_values[self._column_index - 1] = value


class FakeRowRange:
    def __init__(self, table: "FakeTable", row_number: int) -> None:
        self.table = table
        self.Row = row_number
        self.Column = 1
        self.values: dict[int, Any] = {}

    def Cells(self, _row_index: int, column_index: int) -> FakeCell:
        return FakeCell(self, column_index)


class FakeListRow:
    def __init__(self, table: "FakeTable", position: int, existing_row: FakeRowRange | None = None) -> None:
        if existing_row is not None:
            self.Range = existing_row
            return

        rows = table.DataBodyRange.Value
        if rows is None:
            rows = []
            table.DataBodyRange.Value = rows
        if position < 1 or position > len(rows) + 1:
            raise ValueError(f"Invalid ListRow position: {position}")

        row_number = position + 1
        self.Range = FakeRowRange(table, row_number)
        rows.insert(position - 1, self.Range.values)
        table.added_rows.append(self.Range.values)
        for existing_row_number in sorted(table.rows_by_number, reverse=True):
            if existing_row_number >= row_number:
                existing_row = table.rows_by_number.pop(existing_row_number)
                existing_row.Row = existing_row_number + 1
                table.rows_by_number[existing_row_number + 1] = existing_row
        table.rows_by_number[row_number] = self.Range


class FakeListRows:
    def __init__(self, table: "FakeTable") -> None:
        self.table = table

    @property
    def Count(self) -> int:
        return len(self.table.DataBodyRange.Value or [])

    def __call__(self, index: int) -> FakeListRow:
        # NOTE: real COM collections (and xlwings' COMRetryObjectWrapper,
        # NOTE: which does not implement __getitem__) are indexed via call
        # NOTE: syntax, e.g. table.ListRows(index) — not table.ListRows[index].
        # NOTE: This fake intentionally omits __getitem__ so tests catch any
        # NOTE: regression back to bracket-subscript access.
        if index < 1 or index > self.Count:
            raise IndexError(index)
        row_number = index + 1
        row = self.table.rows_by_number.get(row_number)
        if row is None:
            raise IndexError(index)
        return FakeListRow(self.table, index, existing_row=row)

    def Add(self, Position: int | None = None) -> FakeListRow:
        position = Position if Position is not None else self.Count + 1
        return FakeListRow(self.table, position)


class FakeRange:
    def __init__(self, value: Any) -> None:
        self.Value = value


class FakeTable:
    def __init__(self, headers: list[str], rows: list[list[Any]]) -> None:
        self.HeaderRowRange = FakeRange([headers])
        self.DataBodyRange = FakeRange(rows if rows else None)
        self.ListRows = FakeListRows(self)
        self.added_rows: list[dict[int, Any]] = []
        self.rows_by_number: dict[int, FakeRowRange] = {}
        for row_index, row in enumerate(rows or [], start=2):
            row_range = FakeRowRange(self, row_index)
            row_range.values = {index + 1: value for index, value in enumerate(row)}
            self.rows_by_number[row_index] = row_range


class FakeSheetApi:
    def __init__(self, sheet: "FakeSheet") -> None:
        self._sheet = sheet

    def ListObjects(self, name: str) -> FakeTable:
        if name != TABLE_NAME or self._sheet.list_object_name != TABLE_NAME:
            raise KeyError(name)
        return self._sheet._table


class FakeSheet:
    def __init__(self, table: FakeTable, name: str = SHEET_NAME, *, list_object_name: str | None = None) -> None:
        self.api = FakeSheetApi(self)
        self.name = name
        self._table = table
        self.list_object_name = list_object_name
        self.conversion_calls: list[tuple[int, int, int, str]] = []
        self.conversion_error: Exception | None = None
        # Default: every ticker resolves to itself, mirroring a working Stocks lookup.
        self.stock_resolver: Any = lambda ticker: ticker

    def symbol_column_index(self) -> int | None:
        headers = self._table.HeaderRowRange.Value[0]
        if STOCK_SYMBOL_COLUMN not in headers:
            return None
        return headers.index(STOCK_SYMBOL_COLUMN) + 1

    def range(self, coords: tuple[int, int]) -> FakeXlwingsCell:
        row_number, column_number = coords
        row = self._table.rows_by_number[row_number]
        relative_column = column_number - row.Column + 1
        return FakeXlwingsCell(row, relative_column, self)


class FakeBooks(list):
    def open(self, fullname: str) -> "FakeBook":
        raise AssertionError(f"Unexpected open() for already-open workbook: {fullname}")


class FakeBook:
    def __init__(self, fullname: str, table: FakeTable, app: "FakeApp", sheet_name: str = SHEET_NAME) -> None:
        self.fullname = fullname
        self.sheets = [FakeSheet(table, sheet_name, list_object_name=TABLE_NAME)]
        self.app = app
        self.saved = False
        self.closed = False

    def save(self) -> None:
        self.saved = True

    def close(self) -> None:
        self.closed = True


class FakeApp:
    def __init__(self, books: list[FakeBook]) -> None:
        self.books = FakeBooks(books)
        self.quit_called = False

    def quit(self) -> None:
        self.quit_called = True


class FakeXw:
    def __init__(self, app: FakeApp) -> None:
        self.apps = [app]

    def App(self, *args: Any, **kwargs: Any) -> Any:
        raise AssertionError(f"Unexpected App() call for already-open workbook: {args} {kwargs}")


def _trade(
    stock: str = "SPY",
    open_date: date | None = date(2024, 1, 2),
    quantity: float = 1.0,
    side: str = "B",
    underlying: str | None = None,
    strike: float = 450.0,
    lot_id: str = "lot-1",
) -> CanonicalTrade:
    return CanonicalTrade(
        lot_id=lot_id,
        trade_id="",
        underlying=underlying if underlying is not None else stock,
        symbol="SPY 240119C00450000",
        open_date=open_date,
        exp_date=date(2024, 1, 19),
        call_or_put="Call",
        side=side,
        strike=strike,
        stock_price_open=470.0,
        premium=2.0,
        quantity=quantity,
        fees=None,
        exit_price=3.0,
        close_date=date(2024, 1, 5),
        account="Fidelity",
        stock=stock,
    )


def test_write_trades_uses_column_mapping(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Stock Price DOC", "DTE", "Current Stock Price", "Break Even Price",
               "Strike Price", "Premium", "C", "Collateral", "(Put) Margin Cash Reserve",
               "(Call) Cost Basis/Share", "Fees", "Exit Price", "Close Date",
               "Profit/Loss", "Days Held", "Return on Capital",
               "Annualized ROR for Options", "Margin Annualized ROR",
               "Status", "Account", "Source"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade()
    trade.status = "Closed"
    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert book.saved is True
    assert len(table.added_rows) == 1

    row = table.added_rows[0]
    # Column positions (1-based): Stock=1, Open Date=3, Exp Date=4, C/P=5, B/S=6,
    # Strike Price=11, Premium=12, C=13, Exit Price=18, Close Date=19, Account=26
    assert row[1] == "SPY"  # Stock (Col A)
    assert row[3] == date(2024, 1, 2)  # Open Date
    assert row[4] == date(2024, 1, 19)  # Exp Date
    assert row[5] == "Call"  # Call or Put
    assert row[6] == "B"  # B/S
    assert row[11] == 450.0  # Strike Price
    assert row[12] == 2.0  # Premium
    assert row[13] == 1.0  # C (quantity)
    assert row[18] == 3.0  # Exit Price
    assert row[19] == date(2024, 1, 5)  # Close Date
    assert row[25] == "Closed"  # Status
    assert row[26] == "Fidelity"  # Account
    # Formula columns should NOT be written
    assert 8 not in row  # DTE
    assert 9 not in row  # Current Stock Price
    assert 10 not in row  # Break Even Price


@pytest.mark.parametrize("has_close_event_id", [True, False])
def test_write_schwab_trades_preserves_formulas_and_reimport_dedup(
    monkeypatch: Any, tmp_path: Path, has_close_event_id: bool
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "Premium",
        "C",
        "Fees",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    if has_close_event_id:
        headers.append("Close Event ID")
    headers.append("Profit/Loss")
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    content = (
        "Account Trade History\n"
        "Exec Time,Side,Qty,Pos Effect,Symbol,Price,Net Price,Order #\n"
        "03/01/2024 09:30:01,BUY,200,TO OPEN,AMD,150.00,999,O-1\n"
        "03/01/2024 10:30:01,SELL,100,TO CLOSE,AMD,155.00,999,O-2\n"
        "03/01/2024 11:30:01,SELL,100,TO CLOSE,AMD,155.00,999,O-3\n"
        "Cash Balance\n"
        "Date,Time,Type,Ref #,Description,Misc Fees,Commissions & Fees,Amount\n"
    )
    trades = match_trades(parse_schwab_csv_detailed(content, account="Schwab IRA").events)

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, trades)
    table.DataBodyRange.Value = [
        [_row_value(row, index) for index in range(1, len(headers) + 1)]
        for row in table.DataBodyRange.Value
    ]
    repeated = writer.write_trades_detailed(workbook_path, TABLE_NAME, trades)

    assert result.rows_written == 2
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 2
    if has_close_event_id:
        assert len({row[13] for row in table.added_rows}) == 2
    else:
        assert len(table.added_rows) == 2
    row = table.added_rows[0]
    assert row[11] == "Schwab IRA"
    assert isinstance(row[12], str) and row[12].startswith("schwab-")
    assert row[2] == "AMD"  # populated by the workbook's Stock Symbol formula
    if has_close_event_id:
        assert isinstance(row[13], str) and row[13].startswith("schwab-")
        assert 14 not in row  # Profit/Loss formula
    else:
        assert 13 not in row  # Profit/Loss formula


def test_schwab_import_requires_lot_id_column(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Open Date", "B/S", "C", "Status", "Account"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    trade = _trade(lot_id="schwab-fill-1")

    with pytest.raises(ValueError, match="require a 'Lot ID' column"):
        writer.write_trades_detailed(
            workbook_path, TABLE_NAME, [trade], require_lot_id=True
        )

    assert table.added_rows == []
    assert book.saved is False


def test_schwab_distinct_fills_do_not_collapse_on_legacy_key(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Open Date", "B/S", "C", "Lot ID"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    first = _trade(lot_id="schwab-fill-1")
    second = _trade(lot_id="schwab-fill-2")
    first.close_date = second.close_date = None
    first.exit_price = second.exit_price = None

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [first, second], require_lot_id=True
    )

    assert result.rows_written == 2
    assert {row[5] for row in table.added_rows} == {
        "schwab-fill-1",
        "schwab-fill-2",
    }


def test_schwab_reimport_matches_blank_lot_id_without_backfill(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    table = FakeTable(
        headers,
        [
            [
                "SPY",
                "SPY",
                date(2024, 1, 2),
                "B",
                1.0,
                None,
                None,
                "Open",
                "Fidelity",
                "",
            ]
        ],
    )
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(lot_id="schwab-open-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 1
    assert result.unreconciled_closes == []
    assert table.rows_by_number[2].values[10] == ""
    assert table.rows_by_number[2].values[6] == 3.0


def test_schwab_reimport_dedups_existing_open_with_blank_lot_id(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Status",
        "Account",
        "Lot ID",
        "Close Event ID",
    ]
    existing = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        "Open",
        "Fidelity",
        "",
    ]
    table = FakeTable(headers, [existing.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    reopened = _trade(lot_id="schwab-open-1")
    reopened.close_date = None
    reopened.exit_price = None

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [reopened], require_lot_id=True
    )

    assert result.rows_written == 0
    assert result.skipped_duplicates == 1
    assert table.DataBodyRange.Value == [existing]


def test_schwab_reimport_dedups_close_against_blank_lot_without_close_event_id(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    existing = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "",
    ]
    table = FakeTable(headers, [existing.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(lot_id="schwab-open-1")
    close.close_event_id = "schwab-close-1"

    first = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )
    table.DataBodyRange.Value = [
        [_row_value(row, index) for index in range(1, len(headers) + 1)]
        for row in table.DataBodyRange.Value
    ]
    repeated = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert first.rows_written == 1
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 1
    assert len(table.DataBodyRange.Value) == 1
    assert table.DataBodyRange.Value[0][9] == ""


def test_fidelity_close_with_different_nonblank_lot_id_is_not_deduplicated(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
        "Close Event ID",
    ]
    existing = [
        "SPY",
        "SPY",
        date(2024, 1, 1),
        "B",
        1.0,
        3.0,
        date(2024, 1, 5),
        "Closed",
        "Fidelity",
        "older-opening-lot",
        "",
    ]
    table = FakeTable(headers, [existing.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(
        open_date=date(2024, 1, 2),
        lot_id="new-opening-lot",
    )
    close.close_event_id = "new-close-event"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=False
    )

    assert result.rows_written == 1
    assert result.skipped_duplicates == 0
    assert len(table.added_rows) == 1
    assert table.added_rows[0][10] == "new-opening-lot"
    assert table.added_rows[0][11] == "new-close-event"





def test_schwab_flags_ambiguous_blank_lot_rows_for_review(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    open_row = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "",
    ]
    table = FakeTable(headers, [open_row.copy(), open_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(lot_id="schwab-open-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 0
    assert len(result.unreconciled_closes) == 1
    assert "multiple historical open rows" in result.unreconciled_closes[0][1]
    assert table.DataBodyRange.Value == [open_row, open_row]


def test_schwab_flags_ambiguous_blank_lot_rows_for_close_only_fill(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    open_row = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "",
    ]
    table = FakeTable(headers, [open_row.copy(), open_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(open_date=None, lot_id="schwab-close-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 0
    assert len(result.unreconciled_closes) == 1
    assert "close-only fill" in result.unreconciled_closes[0][1]
    assert table.DataBodyRange.Value == [open_row, open_row]


def test_schwab_close_only_uses_fifo_when_persisted_dates_are_distinct(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    old_row = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "lot-old",
    ]
    new_row = [*old_row]
    new_row[2] = date(2024, 1, 3)
    new_row[9] = "lot-new"
    table = FakeTable(headers, [old_row.copy(), new_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(open_date=None, lot_id="schwab-close-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 1
    assert result.unreconciled_closes == []
    assert table.rows_by_number[2].values[6] == 3.0
    assert table.rows_by_number[3].values[6] is None
    assert table.rows_by_number[2].values[10] == "lot-old"


def test_schwab_close_only_flags_unknown_fifo_date(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    dated_row = [
        "SPY",
        "SPY",
        date(2024, 1, 2),
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "lot-dated",
    ]
    unknown_row = [*dated_row]
    unknown_row[2] = None
    unknown_row[9] = "lot-unknown"
    table = FakeTable(headers, [dated_row.copy(), unknown_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(open_date=None, lot_id="schwab-close-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 0
    assert len(result.unreconciled_closes) == 1
    assert "unique, parseable FIFO order" in result.unreconciled_closes[0][1]
    assert table.DataBodyRange.Value == [dated_row, unknown_row]


def test_schwab_close_only_flags_only_candidate_with_unknown_date(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
    ]
    unknown_row = [
        "SPY",
        "SPY",
        None,
        "B",
        1.0,
        None,
        None,
        "Open",
        "Fidelity",
        "lot-unknown",
    ]
    table = FakeTable(headers, [unknown_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(open_date=None, lot_id="schwab-close-1")
    close.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, [close], require_lot_id=True
    )

    assert result.rows_written == 0
    assert len(result.unreconciled_closes) == 1
    assert "unique, parseable FIFO order" in result.unreconciled_closes[0][1]
    assert table.DataBodyRange.Value == [unknown_row]


def test_lot_only_keys_preserve_distinct_closes_and_open_identity() -> None:
    first = _trade(lot_id="lot-1", quantity=1.0)
    first.close_event_id = "close-1"
    second = _trade(lot_id="lot-1", quantity=1.0)
    second.exit_price = 4.0
    second.close_event_id = "close-2"
    headers = ["Stock", "Open Date", "B/S", "C", "Exit Price", "Close Date", "Lot ID"]

    assert writer._make_dedup_key(first, headers) != writer._make_dedup_key(
        second, headers
    )

    table = FakeTable(
        headers,
        [
            [
                "SPY",
                date(2024, 1, 2),
                "B",
                1.0,
                3.0,
                date(2024, 1, 5),
                "lot-1",
            ]
        ],
    )
    existing = writer._existing_dedup_keys(table, headers)

    assert "lotid:lot-1" in existing
    assert writer._make_dedup_key(first, headers) in existing

    headers_with_close_id = headers + ["Close Event ID"]
    first.close_event_id = "close-1"
    table_with_close_id = FakeTable(
        headers_with_close_id,
        [
            [
                "SPY",
                date(2024, 1, 2),
                "B",
                1.0,
                3.0,
                date(2024, 1, 5),
                "lot-1",
                "close-1",
            ]
        ],
    )
    existing_with_close_id = writer._existing_dedup_keys(
        table_with_close_id, headers_with_close_id
    )
    assert "lotid:lot-1" in existing_with_close_id
    assert writer._make_dedup_key(first, headers_with_close_id) in existing_with_close_id


def test_schwab_overlap_uses_persisted_lot_id_for_same_day_lots(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Stock Symbol",
        "Open Date",
        "B/S",
        "Premium",
        "C",
        "Exit Price",
        "Close Date",
        "Status",
        "Account",
        "Lot ID",
        "Close Event ID",
    ]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    first_export = (
        "Account Trade History\n"
        "Exec Time,Side,Qty,Pos Effect,Symbol,Price,Order #\n"
        "04/01/2024 10:00:01,BUY,100,TO OPEN,AMD,150,O-1\n"
        "04/01/2024 10:00:02,BUY,100,TO OPEN,AMD,150,O-2\n"
        "Cash Balance\n"
        "Date,Time,Type,Description\n"
    )
    first_trades = match_trades(
        parse_schwab_csv_detailed(first_export, account="Schwab IRA").events
    )
    assert writer.write_trades_detailed(workbook_path, TABLE_NAME, first_trades).rows_written == 2
    table.DataBodyRange.Value = [
        [_row_value(row, index) for index in range(1, len(headers) + 1)]
        for row in table.DataBodyRange.Value
    ]

    overlapping_export = first_export.replace(
        "Cash Balance",
        "04/02/2024 10:00:00,SELL,100,TO CLOSE,AMD,155,C-1\nCash Balance",
    )
    overlapping_trades = match_trades(
        parse_schwab_csv_detailed(overlapping_export, account="Schwab IRA").events
    )
    closed_trade = next(trade for trade in overlapping_trades if trade.close_date)
    col_indices = {
        name: headers.index(name) if name in headers else None
        for name in writer.DEDUP_COLUMNS
    }
    row_matches = [
        writer._row_matches_trade(
            row,
            headers,
            closed_trade,
            col_indices,
            headers.index("Stock Symbol"),
            headers.index("Account"),
        )
        for row in table.DataBodyRange.Value
    ]
    assert writer._find_existing_row_to_update(
        table, headers, closed_trade
    ) is not None, (
        closed_trade.lot_id,
        [trade.lot_id for trade in first_trades],
        row_matches,
        table.DataBodyRange.Value,
    )
    result = writer.write_trades_detailed(
        workbook_path, TABLE_NAME, overlapping_trades
    )

    assert result.rows_written == 1
    persisted = table.DataBodyRange.Value
    closed = [row for row in persisted if row[6] == 155.0]
    assert len(closed) == 1, persisted
    assert closed[0][10] == first_trades[0].lot_id
    assert closed[0][11].startswith("schwab-")
    assert sum(row[8] == "Open" for row in persisted) == 1


def test_write_trades_dedups_legacy_closed_row_with_blank_close_event_id(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock",
        "Open Date",
        "B/S",
        "C",
        "Exit Price",
        "Close Date",
        "Lot ID",
        "Close Event ID",
    ]
    table = FakeTable(
        headers,
        [["SPY", date(2024, 1, 2), "B", 1.0, 3.0, date(2024, 1, 5), "lot-1", ""]],
    )
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(lot_id="lot-1")
    trade.close_event_id = "schwab-close-1"

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [trade])

    assert result.rows_written == 0
    assert result.skipped_duplicates == 1


@pytest.mark.parametrize("cover_quantity", [4, 10])
def test_write_trades_reconciles_short_stock_cover(
    monkeypatch: Any, tmp_path: Path, cover_quantity: int
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "Premium", "C",
               "Fees", "Exit Price", "Close Date", "Status", "Account", "Profit/Loss"]
    long_row = ["AMZN", "AMZN", date(2026, 10, 28), "C", 230, 0.1,
                1.0, None, None, "Open", "Fidelity", "=long-formula"]
    short_row = ["AMZN", "AMZN", date(2026, 10, 28), "C", 231.3, -0.1,
                 1.0, None, None, "Open", "Fidelity", "=short-formula"]
    table = FakeTable(headers, [long_row.copy(), short_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    content = f"""Date,Activity Description,Symbol,Quantity,Price,Commission
Oct-29-2026,YOU BOUGHT SHORT COVER,AMZN,{cover_quantity},229.08,0.2
"""
    trades = match_trades(parse_fidelity_csv_detailed(content).events)
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, trades)

    assert result.rows_written == 1
    assert table.DataBodyRange.Value[0] == long_row
    if cover_quantity == 10:
        closed_row = table.rows_by_number[3].values
        assert not table.added_rows
    else:
        closed_row = table.added_rows[0]
        remaining_row = table.DataBodyRange.Value[1]
        assert remaining_row[5] == pytest.approx(-0.06)
        assert remaining_row[6] == pytest.approx(0.6)
        assert remaining_row[7:10] == [None, None, "Open"]
        assert remaining_row[11] == "=short-formula"
    assert closed_row[4] == "C"
    assert closed_row[5] == 231.3
    assert closed_row[6] == pytest.approx(-cover_quantity / 100)
    assert closed_row[7] == pytest.approx(0.2 + cover_quantity / 10)
    assert closed_row[8] == 229.08
    assert closed_row[9] == date(2026, 10, 29)
    if cover_quantity == 4:
        assert 12 not in closed_row
    else:
        assert closed_row[12] == "=short-formula"

    table.DataBodyRange.Value = [
        [_row_value(row, index) for index in range(1, len(headers) + 1)]
        for row in table.DataBodyRange.Value
    ]
    repeated = writer.write_trades_detailed(workbook_path, TABLE_NAME, trades)
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 1


def test_write_trades_inserts_below_last_populated_row(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    existing_row = ["AAPL", date(2024, 1, 1), "B", 1.0]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [existing_row, blank_row.copy(), blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert table.DataBodyRange.Value[0] == existing_row
    assert table.DataBodyRange.Value[1].get(1) == "SPY"
    assert table.DataBodyRange.Value[2:] == [blank_row, blank_row]


def test_write_trades_ignores_formula_only_trailing_rows(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C", "Status"]
    existing_row = ["AAPL", date(2024, 1, 1), "B", 1.0, "Open"]
    formula_only_row = [None, None, None, None, ""]
    table = FakeTable(headers, [existing_row, formula_only_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert table.DataBodyRange.Value[0] == existing_row
    assert table.DataBodyRange.Value[1].get(1) == "SPY"
    assert table.DataBodyRange.Value[2] == formula_only_row


def test_write_trades_preserves_order_above_trailing_blank_rows(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    existing_row = ["AAPL", date(2024, 1, 1), "B", 1.0]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [existing_row, blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trades = [_trade(stock="SPY"), _trade(stock="QQQ", quantity=2.0)]
    written = writer.write_trades(workbook_path, TABLE_NAME, trades)

    assert written == 2
    assert table.DataBodyRange.Value[0] == existing_row
    assert [row.get(1) for row in table.DataBodyRange.Value[1:3]] == ["SPY", "QQQ"]
    assert table.DataBodyRange.Value[3] == blank_row


def test_write_trades_inserts_new_rows_by_open_date(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    existing_row_1 = ["AAPL", date(2024, 1, 1), "B", 1.0]
    existing_row_2 = ["MSFT", date(2024, 1, 3), "B", 1.0]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [existing_row_1, existing_row_2, blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(stock="SPY", open_date=date(2024, 1, 2), quantity=2.0, lot_id="lot-new")
    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    rows = table.DataBodyRange.Value
    assert [_row_value(row, 1) for row in rows[:3]] == ["AAPL", "SPY", "MSFT"]
    assert [_row_value(row, 2) for row in rows[:3]] == [date(2024, 1, 1), date(2024, 1, 2), date(2024, 1, 3)]


def _row_value(row: Any, column_index: int) -> Any:
    """Read a 1-based column value from a table row that may be a plain list
    (existing/original test fixture rows) or a dict (rows newly added via
    FakeListRows.Add, keyed by 1-based column index — see FakeRowRange)."""
    if isinstance(row, dict):
        return row.get(column_index)
    return row[column_index - 1]


def test_write_trades_groups_new_rows_with_matching_ticker_and_open_date(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    aapl_existing = ["AAPL", date(2024, 1, 1), "B", 1.0]
    msft_existing = ["MSFT", date(2024, 1, 1), "B", 1.0]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [aapl_existing, msft_existing, blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    # Same ticker + Open Date as the existing rows, but a different quantity so
    # neither is treated as a dedup of the existing row.
    aapl_new = _trade(stock="AAPL", open_date=date(2024, 1, 1), quantity=2.0, lot_id="aapl-new")
    aapl_new.exit_price = None
    aapl_new.close_date = None
    msft_new = _trade(stock="MSFT", open_date=date(2024, 1, 1), quantity=2.0, lot_id="msft-new")
    msft_new.exit_price = None
    msft_new.close_date = None

    written = writer.write_trades(workbook_path, TABLE_NAME, [aapl_new, msft_new])

    assert written == 2
    rows = table.DataBodyRange.Value
    # New AAPL row is grouped directly after the existing AAPL row, and the new
    # MSFT row is grouped directly after the (now-shifted) existing MSFT row —
    # rather than both being appended after the trailing blank row.
    assert [_row_value(row, 1) for row in rows] == ["AAPL", "AAPL", "MSFT", "MSFT", None]
    assert [_row_value(row, 2) for row in rows[:4]] == [date(2024, 1, 1)] * 4


def test_write_trades_groups_close_only_trade_by_ticker_without_open_date(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    aapl_row_1 = ["AAPL", date(2024, 1, 1), "B", 1.0]
    aapl_row_2 = ["AAPL", date(2024, 1, 5), "B", 1.0]
    msft_row = ["MSFT", date(2024, 1, 1), "B", 1.0]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [aapl_row_1, aapl_row_2, msft_row, blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    # Neither AAPL row was open when this close occurred. Group the unmatched
    # close with the other AAPL rows rather than appending it at the end.
    close_only = _trade(stock="AAPL", open_date=None, quantity=5.0, lot_id="close-only")
    close_only.close_date = date(2023, 12, 31)

    written = writer.write_trades(workbook_path, TABLE_NAME, [close_only])

    assert written == 1
    rows = table.DataBodyRange.Value
    assert [_row_value(row, 1) for row in rows] == ["AAPL", "AAPL", "AAPL", "MSFT", None]
    # The new row is placed right after the last existing AAPL row (2024-01-05),
    # not after the first one.
    assert _row_value(rows[2], 2) is None  # close-only trade has no Open Date to write


def test_write_trades_inserts_at_start_of_blank_table(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    blank_row = [None, None, None, None]
    table = FakeTable(headers, [blank_row.copy(), blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert table.DataBodyRange.Value[0][1] == "SPY"
    assert table.DataBodyRange.Value[1:] == [blank_row, blank_row]


def test_write_trades_dedup_by_composite_key(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Stock Price DOC", "DTE", "Current Stock Price", "Break Even Price",
               "Strike Price", "Premium", "C", "Collateral", "(Put) Margin Cash Reserve",
               "(Call) Cost Basis/Share", "Fees", "Exit Price", "Close Date",
               "Profit/Loss", "Days Held", "Return on Capital",
               "Annualized ROR for Options", "Margin Annualized ROR",
               "Status", "Account", "Source"]
    # Existing row: Stock=SPY, Open Date=2024-01-02 (serial 45293), B/S=B, C=1
    existing_rows = [["SPY", "SPY", 45293, None, "C", "B", None, None, None, None,
                      450.0, 2.0, 1.0, None, None, None, None, 3.0, 45296,
                      None, None, None, None, None, None, "Fidelity", None]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    # Try to write the same trade — should be deduped
    trade = _trade()
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [trade])

    assert result.rows_written == 0
    assert result.skipped_duplicates == 1
    assert len(table.added_rows) == 0


def test_write_trades_does_not_dedup_same_day_trades_with_different_strikes(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """Regression test for issue #43: index options (e.g. SPXW/SPX) all resolve to
    the same "Stock" display name via UNDERLYING_DISPLAY_MAP, so same-day trades on
    different strikes with the same side/quantity must not collide on the composite
    dedup key and be incorrectly skipped."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Stock Price DOC", "DTE", "Current Stock Price", "Break Even Price",
               "Strike Price", "Premium", "C", "Collateral", "(Put) Margin Cash Reserve",
               "(Call) Cost Basis/Share", "Fees", "Exit Price", "Close Date",
               "Profit/Loss", "Days Held", "Return on Capital",
               "Annualized ROR for Options", "Margin Annualized ROR",
               "Status", "Account", "Source"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade_a = _trade(stock="S&P 500 INDEX", underlying="SPXW", strike=7740.0, lot_id="lot-7740")
    trade_b = _trade(stock="S&P 500 INDEX", underlying="SPXW", strike=7725.0, lot_id="lot-7725")

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade_a, trade_b])

    assert written == 2
    assert len(table.added_rows) == 2


def test_write_trades_does_not_dedup_persisted_row_with_different_strike(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """Regression test for issue #43 exercising the persisted-row path: a same-day,
    same-side/quantity trade on a different strike must not be treated as a
    duplicate of an existing row already written to the table in a prior run."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date",
               "Status", "Account"]
    # Existing persisted row: S&P 500 INDEX, 2024-01-02, B, strike 7740.
    existing_rows = [["S&P 500 INDEX", "SPXW", date(2024, 1, 2), date(2024, 1, 19), "C", "B",
                      7740.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(stock="S&P 500 INDEX", underlying="SPXW", strike=7725.0, lot_id="lot-7725")
    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert len(table.added_rows) == 1


def test_write_trades_reconciles_close_to_correct_row_among_matching_strikes(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """A close-only trade must reconcile to the open row whose strike matches its
    own, not raise an ambiguous-match error, when two open rows share the same
    Stock/B-S/C/Account but differ only by Strike Price."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date",
               "Status", "Account"]
    existing_rows = [
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         460.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=1.0, side="B", strike=450.0, lot_id="lot-450")
    trade.account = "Fidelity"
    trade.status = "Closed"
    trade.exit_price = 3.0
    trade.close_date = date(2024, 1, 5)

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert len(table.added_rows) == 0
    unmatched_row = table.DataBodyRange.Value[0]
    matched_row = table.DataBodyRange.Value[1]
    assert unmatched_row[6] == 460.0
    assert unmatched_row[11] is None
    assert matched_row[6] == 450.0
    assert matched_row[10] == 3.0
    assert matched_row[11] == date(2024, 1, 5)
    assert matched_row[12] == "Closed"


def test_write_trades_does_not_dedup_same_composite_trades_with_different_lot_id(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """When the workbook has a Lot ID column, two legitimate lots that share the
    same Stock/Open Date/B-S/C/Strike Price (e.g. the same contract opened twice
    on the same day with the same side and quantity) must not collide on the
    composite key — CanonicalTrade.lot_id is the primary dedup discriminator."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date",
               "Status", "Account", "Lot ID"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade_a = _trade(lot_id="lot-a")
    trade_b = _trade(lot_id="lot-b")

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade_a, trade_b])

    assert written == 2
    assert len(table.added_rows) == 2
    assert {row.get(15) for row in table.DataBodyRange.Value} == {"lot-a", "lot-b"}


def test_write_trades_dedups_persisted_row_by_lot_id(monkeypatch: Any, tmp_path: Path) -> None:
    """A trade whose lot_id matches an existing row's persisted Lot ID value must
    be treated as a duplicate, even when re-imported with different composite
    field formatting (dedup should key off Lot ID, not the composite fields,
    when the column is present)."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date",
               "Status", "Account", "Lot ID"]
    existing_rows = [["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "C", "B",
                      450.0, 2.0, 1.0, None, None, None, "Open", "Fidelity", "lot-1"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(lot_id="lot-1")
    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 0
    assert len(table.added_rows) == 0


def test_write_trades_updates_existing_open_row_for_close_trade(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
                      450.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=1.0, side="B")
    trade.status = "Closed"
    trade.exit_price = 3.0
    trade.close_date = date(2024, 1, 5)

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert len(table.added_rows) == 0
    updated_row = table.DataBodyRange.Value[0]
    assert updated_row[1] == "SPY"
    assert updated_row[2] == date(2024, 1, 2)
    assert updated_row[10] == 3.0
    assert updated_row[11] == date(2024, 1, 5)
    assert updated_row[12] == "Closed"


def test_write_trades_splits_partial_close_against_larger_open_row(monkeypatch: Any, tmp_path: Path) -> None:
    """Two separate closing tickets for less than an existing open row's full
    quantity must reconcile against that row instead of being written as new,
    open-data-less rows.

    Regression test for https://github.com/ryankmcintyre/trade-ledger/issues/47:
    an open equity position of 151 shares closed via two sell tickets (50 then
    101 shares) previously failed to match the existing open row at all (its
    quantity didn't equal either ticket's quantity), so both were appended as
    brand new rows with no open-side data.
    """
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
                      None, 40.53, 151.0, None, None, None, "Open", "BrokerageLink"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    first_close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=50.0,
        fees=None,
        exit_price=46.4615,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )
    second_close = CanonicalTrade(
        lot_id="close-2",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=101.0,
        fees=None,
        exit_price=45.7,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [first_close, second_close])

    assert written == 2
    # The first close is written as its own new row carrying the original
    # open-side data (Open Date, Premium) from the existing open row.
    assert len(table.added_rows) == 1
    new_row = table.added_rows[0]
    assert new_row[1] == "XOMX"  # Stock
    assert new_row[3] == date(2026, 6, 3)  # Open Date
    assert new_row[8] == 40.53  # Premium
    assert new_row[9] == 50.0  # C (quantity)
    assert new_row[11] == 46.4615  # Exit Price
    assert new_row[12] == date(2026, 8, 10)  # Close Date
    assert new_row[13] == "Closed"  # Status

    # The original open row is fully closed in place by the second ticket:
    # it was already shrunk to 101 by the first (partial) close, so this
    # ticket's quantity matches it exactly and its close-side columns are
    # now populated.
    updated_row = table.DataBodyRange.Value[0]
    assert updated_row[8] == 101.0  # C (quantity) reduced then closed exactly
    assert updated_row[10] == 45.7  # Exit Price
    assert updated_row[11] == date(2026, 8, 10)  # Close Date
    assert updated_row[12] == "Closed"  # Status


def test_write_trades_partial_close_split_allocates_fees_proportionally(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """The existing open row's own opening fees must be split proportionally
    between the row that stays open and the new row created for the closed
    portion, with the closed portion's share added to the incoming close's
    own fees rather than dropped."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
                      None, 40.53, 100.0, 10.0, None, None, "Open", "BrokerageLink"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=40.0,
        fees=1.0,
        exit_price=46.4615,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [close])

    assert written == 1
    new_row = table.added_rows[0]
    # 40 of the row's original 100-share, $10 opening fees is $4.00, plus the
    # incoming close ticket's own $1.00 fee.
    assert new_row[10] == pytest.approx(5.0)  # Fees

    updated_row = table.DataBodyRange.Value[0]
    assert updated_row[8] == 60.0  # C (quantity) reduced
    # The remaining 60 shares keep their proportional $6.00 share of the
    # original opening fees.
    assert updated_row[9] == pytest.approx(6.0)  # Fees


def test_write_trades_skips_reprocessed_partial_close_split(monkeypatch: Any, tmp_path: Path) -> None:
    """Re-importing a closing ticket that was already reconciled into a split
    row in a previous run must not shrink the (already-shrunk) open row a
    second time."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    # The open row was already shrunk from 151 to 101 by a prior run's first
    # close, and the split "Closed" row for the first 50-share close already
    # exists in the table (composite key already present).
    existing_rows = [
        ["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
         None, 40.53, 101.0, None, None, None, "Open", "BrokerageLink"],
        ["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
         None, 40.53, 50.0, None, 46.4615, date(2026, 8, 10), "Closed", "BrokerageLink"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    # Re-imported ticket for the same 50-share close (no Lot ID column here,
    # so dedup relies on the composite key derived after merging open fields).
    duplicate_close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=50.0,
        fees=None,
        exit_price=46.4615,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [duplicate_close])

    assert result.rows_written == 0
    assert result.skipped_duplicates == 1
    assert len(table.added_rows) == 0
    # The still-open row must remain untouched at 101 shares.
    assert table.DataBodyRange.Value[0][8] == 101.0


def test_write_trades_distinct_equal_quantity_closes_do_not_collide(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """Two distinct closing tickets of the same quantity against the same open
    lot, closed on different dates/prices, must both be reconciled instead of
    the second being treated as a duplicate of the first."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
                      None, 40.53, 300.0, None, None, None, "Open", "BrokerageLink"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    def _close(lot_id: str, exit_price: float, close_date: date) -> CanonicalTrade:
        return CanonicalTrade(
            lot_id=lot_id,
            trade_id="",
            underlying="XOMX",
            symbol="XOMX",
            open_date=None,
            exp_date=None,
            call_or_put=None,
            side="C",
            strike=None,
            stock_price_open=None,
            premium=None,
            quantity=50.0,
            fees=None,
            exit_price=exit_price,
            close_date=close_date,
            account="BrokerageLink",
            stock="XOMX",
            status="Closed",
        )

    first_close = _close("close-1", 46.4615, date(2026, 8, 10))
    second_close = _close("close-2", 45.0, date(2026, 8, 11))

    written = writer.write_trades(workbook_path, TABLE_NAME, [first_close, second_close])

    # Both closes must be reconciled as their own split rows rather than the
    # second being skipped as a false-positive duplicate of the first.
    assert written == 2
    assert len(table.added_rows) == 2
    assert table.added_rows[0][11] == 46.4615  # Exit Price
    assert table.added_rows[1][11] == 45.0  # Exit Price
    # 300 - 50 - 50 = 200 shares remain open.
    assert table.DataBodyRange.Value[0][8] == 200.0


def test_write_trades_reimporting_fully_closed_ticket_does_not_duplicate(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """Re-importing a closing ticket that already fully closed an existing open
    row (no remaining open quantity) in a previous run must not append a
    duplicate row, even though the now-closed row no longer qualifies as an
    open candidate."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    # The row was already fully closed in place by a prior run.
    existing_rows = [["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
                      None, 40.53, 50.0, None, 46.4615, date(2026, 8, 10), "Closed", "BrokerageLink"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    duplicate_close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=50.0,
        fees=None,
        exit_price=46.4615,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [duplicate_close])

    assert written == 0
    assert len(table.added_rows) == 0


def test_write_trades_prefers_exact_quantity_match_over_partial_candidate(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """When both an exact-quantity row and a larger, partially-open row could
    satisfy a close, the exact match must be closed outright rather than
    treated as ambiguous or folded into a partial-close split."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [
        ["XOMX", "XOMX", date(2026, 6, 1), None, None, "C",
         None, 40.53, 50.0, None, None, None, "Open", "BrokerageLink"],
        ["XOMX", "XOMX", date(2026, 6, 3), None, None, "C",
         None, 41.00, 100.0, None, None, None, "Open", "BrokerageLink"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="XOMX",
        symbol="XOMX",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=50.0,
        fees=None,
        exit_price=46.4615,
        close_date=date(2026, 8, 10),
        account="BrokerageLink",
        stock="XOMX",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [close])

    assert written == 1
    assert len(table.added_rows) == 0  # No split row — the exact match closed in place.

    updated_rows = table.DataBodyRange.Value
    assert updated_rows[0][8] == 50.0  # The 50-share row closed exactly.
    assert updated_rows[0][10] == 46.4615  # Exit Price
    assert updated_rows[0][11] == date(2026, 8, 10)  # Close Date
    assert updated_rows[0][12] == "Closed"  # Status
    # The 100-share row is left untouched and still open.
    assert updated_rows[1][8] == 100.0
    assert updated_rows[1][12] == "Open"


def test_write_trades_preserves_existing_stock_cell_when_updating_row(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [["SPY-LINKED", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
                      450.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"]]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=1.0, side="B")
    trade.status = "Closed"
    trade.exit_price = 3.0
    trade.close_date = date(2024, 1, 5)

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert len(table.added_rows) == 0
    updated_row = table.DataBodyRange.Value[0]
    assert updated_row[0] == "SPY-LINKED"


def test_write_trades_matches_single_open_row_when_blank_rows_present(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """A trailing blank/unused table row must never be counted as an ambiguous match.

    Regression test for https://github.com/ryankmcintyre/trade-ledger/issues/41: a close-only
    trade with no Open Date of its own (e.g. a sell with no matching buy in the CSV) previously
    matched both the single real open row *and* any blank template rows in the table, because
    every comparison in `_row_matches_trade` trivially passed against blank cells.
    """
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "C", "Exit Price", "Close Date",
               "Status", "Account"]
    existing_row = ["BB", "BB", date(2026, 8, 5), "C", 5.0, None, None, "Open", "BrokerageLink"]
    blank_row = [None, None, None, None, None, None, None, None, None]
    table = FakeTable(headers, [existing_row, blank_row.copy(), blank_row.copy()])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(stock="BB", open_date=None, quantity=5.0, side="C")
    trade.account = "Fidelity"
    trade.status = "Closed"
    trade.exit_price = 8.825
    trade.close_date = date(2026, 8, 4)

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    assert len(table.added_rows) == 1
    assert table.DataBodyRange.Value[0] == existing_row
    appended_row = table.DataBodyRange.Value[1]
    assert appended_row.get(1) == "BB"
    assert appended_row.get(6) == 8.825
    assert appended_row.get(7) == date(2026, 8, 4)
    assert appended_row.get(9) == "Fidelity"
    assert table.DataBodyRange.Value[2:] == [blank_row, blank_row]


def test_write_trades_filters_fifo_candidates_by_option_identifiers(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """A close must never be reconciled to a same-account option row with a
    different expiry or contract type, even when both rows share the same
    underlying/side/strike and are larger than the incoming close quantity."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [
        # Wrong expiry — earlier Open Date, so it would win a naive FIFO fallback.
        ["SPY", "SPY", date(2024, 1, 1), date(2024, 1, 12), "Call", "B",
         450.0, 2.0, 2.0, None, None, None, "Open", "Fidelity"],
        # Correct contract: matches the incoming close's Exp Date and Call or Put.
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 2.0, 2.0, None, None, None, "Open", "Fidelity"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="SPY",
        symbol="SPY 240119C00450000",
        open_date=None,
        exp_date=date(2024, 1, 19),
        call_or_put="Call",
        side="B",
        strike=450.0,
        stock_price_open=None,
        premium=None,
        quantity=1.0,
        fees=None,
        exit_price=3.0,
        close_date=date(2024, 1, 5),
        account="Fidelity",
        stock="SPY",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [close])

    assert written == 1
    updated_rows = table.DataBodyRange.Value
    # The wrong-expiry row is untouched.
    assert updated_rows[0][8] == 2.0
    assert updated_rows[0][12] == "Open"
    # The matching-contract row absorbed the partial close and was split.
    assert updated_rows[1][8] == 1.0
    assert updated_rows[1][12] == "Open"
    split_row = table.added_rows[0]
    assert split_row[4] == date(2024, 1, 19)  # Exp Date
    assert split_row[5] == "Call"  # Call or Put
    assert split_row[9] == 1.0  # C
    assert split_row[13] == "Closed"


def test_write_trades_filters_by_option_identifiers_before_exact_quantity(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """A wrong-expiry row that happens to hold the incoming close's exact
    quantity must never be preferred over the correct contract just because
    it satisfies the exact-quantity check first; option-identifier filtering
    must be applied before exact-quantity/uniqueness selection."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    existing_rows = [
        # Wrong expiry, but exact-quantity match for the incoming close.
        ["SPY", "SPY", date(2024, 1, 1), date(2024, 1, 12), "Call", "B",
         450.0, 2.0, 1.0, None, None, None, "Open", "Fidelity"],
        # Correct contract, but a larger quantity than the incoming close.
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 2.0, 2.0, None, None, None, "Open", "Fidelity"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    close = CanonicalTrade(
        lot_id="close-1",
        trade_id="",
        underlying="SPY",
        symbol="SPY 240119C00450000",
        open_date=None,
        exp_date=date(2024, 1, 19),
        call_or_put="Call",
        side="B",
        strike=450.0,
        stock_price_open=None,
        premium=None,
        quantity=1.0,
        fees=None,
        exit_price=3.0,
        close_date=date(2024, 1, 5),
        account="Fidelity",
        stock="SPY",
        status="Closed",
    )

    written = writer.write_trades(workbook_path, TABLE_NAME, [close])

    assert written == 1
    updated_rows = table.DataBodyRange.Value
    # The wrong-expiry (but exact-quantity) row is untouched.
    assert updated_rows[0][8] == 1.0
    assert updated_rows[0][12] == "Open"
    # The correct-contract row absorbed the partial close and was split.
    assert updated_rows[1][8] == 1.0
    assert updated_rows[1][12] == "Open"
    split_row = table.added_rows[0]
    assert split_row[4] == date(2024, 1, 19)  # Exp Date


def test_write_trades_fifo_fallback_uses_real_date_objects(
    monkeypatch: Any, tmp_path: Path
) -> None:
    """FIFO fallback must recognize plain `datetime.date` Open Date values
    (not only Excel serials or `datetime.datetime`) and pick the earliest one,
    rather than treating every row as `date.max` and falling back to table
    order."""
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "C", "Account"]
    existing_rows = [
        # Listed first in the table, but opened later — must lose FIFO to the
        # second row despite being earlier in table order.
        ["SPY", "SPY", date(2024, 6, 10), "B", 100.0, "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 1), "B", 100.0, "Fidelity"],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=50.0, side="B", strike=None)
    trade.exp_date = None
    trade.call_or_put = None
    trade.account = "Fidelity"
    trade.status = "Closed"
    trade.exit_price = 3.0
    trade.close_date = date(2024, 6, 20)

    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    # The earlier-opened (2024-01-01) row must be the one selected and split,
    # not the row that merely appears first in the table.
    updated_rows = table.DataBodyRange.Value
    assert updated_rows[0][4] == 100.0  # untouched
    assert updated_rows[1][4] == 50.0  # reduced by the close
    split_row = table.added_rows[0]
    assert split_row[3] == date(2024, 1, 1)  # Open Date carried from the earliest row


def test_write_trades_uses_fifo_for_equal_quantity_close_matches(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "C", "Account", "Exit Price", "Close Date"]
    existing_rows = [
        ["SPY", "SPY", date(2024, 1, 3), "B", 1.0, "Fidelity", None, None],
        ["SPY", "SPY", date(2024, 1, 2), "B", 1.0, "Fidelity", None, None],
    ]
    table = FakeTable(headers, existing_rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=1.0, side="B")
    trade.exit_price = 3.0
    trade.close_date = date(2024, 1, 5)

    assert writer.write_trades(workbook_path, TABLE_NAME, [trade]) == 1
    assert table.rows_by_number[2].values[7] is None
    assert table.rows_by_number[3].values[7] == 3.0
    assert table.added_rows == []


@pytest.mark.parametrize("old_quantity", [2.0, 3.0])
def test_fidelity_close_uses_oldest_matching_option_row(
    monkeypatch: Any, tmp_path: Path, old_quantity: float
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    table = FakeTable(headers, [
        ["PEP", "PEP", date(2026, 11, 19), date(2027, 1, 15), "Call", "B",
         145.0, 2.43, 2.0, 1.3, None, None, "Open", "Fidelity"],
        ["PEP", "PEP", date(2026, 11, 17), date(2027, 1, 15), "Call", "B",
         145.0, 4.3, old_quantity, 1.3, None, None, "Open", "Fidelity"],
    ])
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    csv = """Date,Activity Description,Symbol,Quantity,Price,Amount,Commission,Fees
Nov-25-2026,YOU SOLD CLOSING TRANSACTION,PEP270115C145,-1,4.5,449.34,0.65,0.01
Nov-25-2026,YOU SOLD CLOSING TRANSACTION,PEP270115C145,-1,4.9,489.32,0.65,0.03
"""
    trades = match_trades(parse_fidelity_csv_detailed(csv).events)
    assert len(trades) == 1
    assert trades[0].quantity == 2.0
    assert trades[0].exit_price == pytest.approx(4.7)

    assert writer.write_trades(workbook_path, TABLE_NAME, trades) == 1
    newer = next(row for row in table.rows_by_number.values() if row.values.get(3) == date(2026, 11, 19))
    assert newer.values[9] == 2.0
    assert newer.values[13] == "Open"
    older_rows = [row.values for row in table.rows_by_number.values()
                  if row.values.get(3) == date(2026, 11, 17)]
    closed = next(row for row in older_rows if row.get(13) == "Closed")
    assert closed[9] == 2.0
    assert closed[11] == pytest.approx(4.7)
    assert closed[12] == date(2026, 11, 25)
    assert closed[8] == 4.3
    if old_quantity > 2:
        remaining = next(row for row in older_rows if row.get(13) == "Open")
        assert remaining[9] == 1.0
        assert remaining[10] == pytest.approx(1.3 / 3)
        assert closed[10] == pytest.approx(trades[0].fees + 1.3 * 2 / 3)
    else:
        assert len(older_rows) == 1
        assert closed[10] == pytest.approx(trades[0].fees + 1.3)

    # Excel returns each inserted row as a sequence, rather than the fake's cell dictionary.
    table.DataBodyRange.Value = [
        [row.get(index + 1) for index in range(len(headers))] if isinstance(row, dict) else row
        for row in table.DataBodyRange.Value
    ]
    repeated = writer.write_trades_detailed(workbook_path, TABLE_NAME, trades)
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 1
    assert newer.values[9] == 2.0
    assert newer.values[13] == "Open"


@pytest.mark.parametrize("account, expiry, call_put", [
    ("Other", date(2024, 1, 19), "Call"),
    ("Fidelity", date(2024, 2, 16), "Call"),
    ("Fidelity", date(2024, 1, 19), "Put"),
])
def test_existing_close_dedup_respects_account_and_option_contract(
    account: str, expiry: date, call_put: str
) -> None:
    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "C", "Exit Price", "Close Date", "Account"]
    table = FakeTable(headers, [
        ["SPY", "SPY", date(2024, 1, 2), expiry, call_put, "B", 450.0, 1.0,
         3.0, date(2024, 1, 5), account],
    ])
    trade = _trade(open_date=None)
    assert writer._existing_close_status(
        headers, trade, table.DataBodyRange.Value, expected_quantity=trade.quantity
    ) == "new"


def test_mixed_matched_and_orphan_close_reimport_uses_full_event_quantity(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
        "Strike Price", "Premium", "C", "Exit Price", "Close Date", "Status",
        "Account", "Close Event ID", "Lot ID",
    ]
    close_event_id = "close-event-1"
    table = FakeTable(headers, [
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 2.0, 1.0, 3.0, date(2024, 1, 5), "Closed", "Fidelity",
         close_event_id, "open-lot-1"],
        ["SPY", "SPY", None, date(2024, 1, 19), "Call", "B",
         450.0, None, 2.0, 3.0, date(2024, 1, 5), "Closed", "Fidelity",
         close_event_id, f"{close_event_id}:close-remainder"],
    ])
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    matched = _trade(open_date=date(2024, 1, 2), quantity=1.0, lot_id="open-lot-1")
    orphan = _trade(open_date=None, quantity=2.0, lot_id=close_event_id)
    matched.close_event_id = orphan.close_event_id = close_event_id
    matched.status = orphan.status = "Closed"

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [matched, orphan])

    assert result.rows_written == 0
    assert result.skipped_duplicates == 2
    assert len(table.DataBodyRange.Value) == 2


@pytest.mark.parametrize("with_lot_id", [False, True])
@pytest.mark.parametrize("quantity", [3.0, 4.0, 6.0])
def test_close_too_large_for_oldest_lot_changes_no_rows(
    monkeypatch: Any, tmp_path: Path, with_lot_id: bool, quantity: float
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status", "Account"]
    rows = [
        ["SPY", "SPY", date(2024, 1, 3), date(2024, 1, 19), "Call", "B",
         450.0, 3.0, 3.0, 3.0, None, None, "Open", "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 2.0, 1.0, 1.0, None, None, "Open", "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 1), date(2024, 2, 16), "Call", "B",
         450.0, 1.0, 5.0, 5.0, None, None, "Open", "Fidelity"],
    ]
    if with_lot_id:
        headers.append("Lot ID")
        for row, lot_id in zip(rows, ["new", "old", "other"]):
            row.append(lot_id)
    table = FakeTable(headers, rows)
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    close = _trade(open_date=None, quantity=quantity, lot_id="aggregated-close")
    close.premium = None
    close.stock_price_open = None
    close.fees = quantity * 0.5
    close.status = "Closed"
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [close])

    assert result.rows_written == result.skipped_duplicates == 0
    [(unreconciled, reason)] = result.unreconciled_closes
    assert unreconciled.quantity == quantity
    assert "oldest eligible" in reason
    assert [(row[8], row[9], row[12]) for row in table.DataBodyRange.Value] == [
        (3.0, 3.0, "Open"), (1.0, 1.0, "Open"), (5.0, 5.0, "Open"),
    ]
    assert not app.books[0].saved


def test_short_stock_cover_does_not_skip_small_oldest_short(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "Premium", "C",
               "Fees", "Exit Price", "Close Date", "Status", "Account"]
    table = FakeTable(headers, [
        ["AMZN", "AMZN", date(2026, 10, 28), "C", 231.3, -0.02, 0.2, None, None, "Open", "Fidelity"],
        ["AMZN", "AMZN", date(2026, 10, 27), "C", 232.0, -0.01, 0.1, None, None, "Open", "Fidelity"],
        ["AMZN", "AMZN", date(2026, 10, 26), "C", 230.0, 0.5, 0.0, None, None, "Open", "Fidelity"],
    ])
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    csv = """Date,Activity Description,Symbol,Quantity,Price,Commission
Oct-29-2026,YOU BOUGHT SHORT COVER,AMZN,2,229.08,0.2
"""
    close = match_trades(parse_fidelity_csv_detailed(csv).events)
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, close)
    assert result.rows_written == 0
    assert result.unreconciled_closes[0][0].quantity == pytest.approx(-0.02)
    assert [(row[5], row[9]) for row in table.DataBodyRange.Value] == [
        (-0.02, "Open"), (-0.01, "Open"), (0.5, "Open"),
    ]


@pytest.mark.parametrize("with_close_event_id", [False, True])
def test_ambiguous_prior_close_does_not_change_open_lot(
    monkeypatch: Any, tmp_path: Path, with_close_event_id: bool
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = ["Stock", "Stock Symbol", "Open Date", "B/S", "C", "Exit Price", "Close Date", "Status", "Account"]
    table = FakeTable(headers, [
        ["SPY", "SPY", date(2024, 1, 2), "B", 1.0, 3.0, date(2024, 1, 5), "Closed", "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 3), "B", 1.0, 3.0, date(2024, 1, 5), "Closed", "Fidelity"],
        ["SPY", "SPY", date(2024, 1, 4), "B", 3.0, None, None, "Open", "Fidelity"],
    ])
    if with_close_event_id:
        headers.append("Close Event ID")
        for row, event_id in zip(table.DataBodyRange.Value, ["a|b", "b|a", None]):
            row.append(event_id)
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    close = _trade(open_date=None, quantity=3.0 if with_close_event_id else 2.0, lot_id="a|b")
    close.status = "Closed"
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [close])
    assert result.rows_written == result.skipped_duplicates == 0
    assert "unique, complete match" in result.unreconciled_closes[0][1]
    assert [row[7] for row in table.DataBodyRange.Value] == ["Closed", "Closed", "Open"]
    assert not app.books[0].saved


@pytest.mark.parametrize("with_lot_id", [False, True])
def test_distinct_closes_in_same_import_are_not_deduplicated(
    monkeypatch: Any, tmp_path: Path, with_lot_id: bool
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    headers = [
        "Stock", "Stock Symbol", "Open Date", "B/S", "C", "Exit Price",
        "Close Date", "Status", "Account", "Close Event ID",
    ]
    rows = [
        ["SPY", "SPY", date(2024, 1, day), "B", 2.0, None, None, "Open", "Fidelity"]
        for day in (1, 2)
    ]
    for row in rows:
        row.append(None)
    if with_lot_id:
        headers.append("Lot ID")
        for row, lot_id in zip(rows, ["open-1", "open-2"]):
            row.append(lot_id)
    table = FakeTable(headers, rows)
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    first = _trade(open_date=None, quantity=2.0, lot_id="first")
    second = _trade(open_date=None, quantity=2.0, lot_id="second")
    first.status = second.status = "Closed"

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [first, second])
    assert result.rows_written == 2
    assert result.skipped_duplicates == 0
    assert all(row[7] == "Closed" for row in table.DataBodyRange.Value)
    close_event_index = headers.index("Close Event ID")
    assert sorted(row[close_event_index] for row in table.DataBodyRange.Value) == [
        "first", "second",
    ]
    if with_lot_id:
        lot_id_index = headers.index("Lot ID")
        assert [row[lot_id_index] for row in table.DataBodyRange.Value] == [
            "open-1", "open-2",
        ]

    repeated = writer.write_trades_detailed(workbook_path, TABLE_NAME, [first, second])
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 2
    assert len(table.DataBodyRange.Value) == 2


@pytest.mark.parametrize("separate_imports", [False, True])
def test_identical_partial_closes_with_distinct_event_ids(
    monkeypatch: Any, tmp_path: Path, separate_imports: bool,
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.touch()
    headers = [
        "Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
        "Strike Price", "C", "Exit Price", "Close Date", "Status", "Account", "Close Event ID",
    ]
    table = FakeTable(headers, [
        ["SPY", "SPY", date(2024, 1, 2), date(2024, 1, 19), "Call", "B",
         450.0, 5.0, None, None, "Open", "Fidelity", None],
    ])
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    trades = [_trade(open_date=None, quantity=1.0, lot_id=f"ticket-{i}") for i in (1, 2)]
    for trade in trades:
        trade.status = "Closed"

    def ingest(batch: list[CanonicalTrade]) -> writer.WriteResult:
        result = writer.write_trades_detailed(workbook_path, TABLE_NAME, batch)
        table.DataBodyRange.Value = [
            [_row_value(row, index) for index in range(1, len(headers) + 1)]
            for row in table.DataBodyRange.Value
        ]
        return result

    if separate_imports:
        assert ingest(trades[:1]).rows_written == 1
        assert ingest(trades[1:]).rows_written == 1
    else:
        assert ingest(trades).rows_written == 2
    rows = table.DataBodyRange.Value
    assert [row[7] for row in rows if row[10] == "Open"] == [3.0]
    assert sorted(row[12] for row in rows if row[10] == "Closed") == ["ticket-1", "ticket-2"]
    repeated = ingest(trades)
    assert repeated.rows_written == 0
    assert repeated.skipped_duplicates == 2
    assert table.DataBodyRange.Value == rows


@pytest.mark.parametrize("with_close_event_column", [False, True])
@pytest.mark.parametrize(
    ("stored_open_date", "stored_lot_id", "expected_written"),
    [(None, "ticket-1", 1), (None, "ticket-2", 0), (date(2024, 1, 2), "opening-lot", 0)],
)
def test_legacy_close_uses_lot_id_only_for_close_only_row(
    monkeypatch: Any, tmp_path: Path, with_close_event_column: bool,
    stored_open_date: date | None, stored_lot_id: str, expected_written: int,
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.touch()
    headers = ["Stock", "Open Date", "B/S", "C", "Exit Price", "Close Date", "Account", "Lot ID"]
    rows = [["SPY", stored_open_date, "B", 1.0, 3.0, date(2024, 1, 5), "Fidelity", stored_lot_id]]
    if with_close_event_column:
        headers.append("Close Event ID")
        rows[0].append(None)
    table = FakeTable(headers, rows)
    app = FakeApp([])
    app.books.append(FakeBook(str(workbook_path.resolve()), table, app))
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trade = _trade(open_date=None, quantity=1.0, lot_id="ticket-2")
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [trade])
    assert result.rows_written == expected_written
    assert result.skipped_duplicates == 1 - expected_written
    assert not result.unreconciled_closes
    assert table.ListRows.Count == 1 + expected_written


@pytest.mark.parametrize(
    ("old_quantity", "id_column"), [(1, "current"), (2, "current"), (3, "current"), (2, "legacy"), (2, None)],
)
def test_fidelity_pep_close_reimport_with_reversed_fills(
    monkeypatch: Any, tmp_path: Path, old_quantity: int, id_column: str | None,
) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.touch()
    csv_path = tmp_path / "history.csv"
    csv_header = "Date,Activity Description,Symbol,Quantity,Price,Commission,Fees\n"
    fills = [
        "Nov-25-2026,YOU SOLD CLOSING TRANSACTION,PEP270115C145,-1,4.5,0.65,0.01\n",
        "Nov-25-2026,YOU SOLD CLOSING TRANSACTION,PEP270115C145,-1,4.9,0.65,0.03\n",
    ]
    csv_path.write_text(csv_header + "".join(fills), encoding="utf-8")
    headers = [
        "Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
        "Strike Price", "Premium", "C", "Fees", "Exit Price", "Close Date", "Status",
        "Account", "Lot ID",
    ]
    rows = [
        ["PEP", "PEP", date(2026, 11, 19), date(2027, 1, 15), "Call", "B",
         145.0, 2.43, 2, 1.3, None, None, "Open", "Fidelity", "open-new"],
        ["PEP", "PEP", date(2026, 11, 17), date(2027, 1, 15), "Call", "B",
         145.0, 4.3, old_quantity, 1.3, None, None, "Open", "Fidelity", "open-old"],
    ]
    if id_column:
        headers.append("Close Event ID")
        for row in rows:
            row.append(None)
    table = FakeTable(headers, rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    def ingest() -> Any:
        return run_pipeline(broker="fidelity", csv_path=csv_path,
                            workbook_path=workbook_path, table_name=TABLE_NAME, account="Fidelity")

    def snapshot() -> list[list[Any]]:
        return [[_row_value(row, index) for index in range(1, len(headers) + 1)]
                for row in table.DataBodyRange.Value]

    first = ingest()
    if old_quantity == 1:
        assert first.rows_ingested == 0
        assert "oldest eligible" in first.unreconciled_closes[0][1]
        assert [row[12] for row in snapshot()] == ["Open", "Open"]
        assert not book.saved
        return
    assert first.rows_ingested == 1
    assert not first.unreconciled_closes
    stored = snapshot()
    closed, = [row for row in stored if row[12] == "Closed"]
    assert (closed[2], closed[8], closed[10]) == (date(2026, 11, 17), 2, 4.7)
    assert next(row for row in stored if row[14] == "open-new")[8:13] == [2, 1.3, None, None, "Open"]
    if old_quantity > 2:
        assert next(row for row in stored if row[14] == "open-old")[8:13] == [
            1, pytest.approx(1.3 / 3), None, None, "Open",
        ]
    else:
        assert closed[14] == "open-old"
    if id_column:
        events = parse_fidelity_csv_detailed(csv_header + "".join(fills)).events
        fill_ids = [event.lot_id for event in events]
        joined = "|".join(sorted(fill_ids))
        assert closed[-1] == joined
        [with_repeated_fill] = match_trades([*events, events[0]])
        assert with_repeated_fill.close_event_id == "|".join(sorted([*fill_ids, fill_ids[0]]))
        if id_column == "legacy":
            closed[-1] = "|".join(sorted(fill_ids, reverse=True))
            assert closed[-1] != joined
    table.DataBodyRange.Value = stored
    csv_path.write_text(csv_header + "".join(reversed(fills)), encoding="utf-8")
    book.saved = False

    repeated = ingest()
    assert repeated.rows_ingested == 0
    assert repeated.rows_skipped == 1
    assert not repeated.unreconciled_closes
    assert snapshot() == stored
    assert not book.saved


def test_write_trades_skips_none_values(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
               "Stock Price DOC", "DTE", "Current Stock Price", "Break Even Price",
               "Strike Price", "Premium", "C", "Collateral", "(Put) Margin Cash Reserve",
               "(Call) Cost Basis/Share", "Fees", "Exit Price", "Close Date",
               "Profit/Loss", "Days Held", "Return on Capital",
               "Annualized ROR for Options", "Margin Annualized ROR",
               "Status", "Account", "Source"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    # Orphan close — no open_date, no premium
    trade = CanonicalTrade(
        lot_id="orphan",
        trade_id="",
        underlying="SOLS",
        symbol="SOLS",
        open_date=None,
        exp_date=None,
        call_or_put=None,
        side="C",
        strike=None,
        stock_price_open=None,
        premium=None,
        quantity=1.0,
        fees=None,
        exit_price=86.3,
        close_date=date(2026, 5, 27),
        account="Fidelity",
        stock="SOLS",
    )
    written = writer.write_trades(workbook_path, TABLE_NAME, [trade])

    assert written == 1
    row = table.added_rows[0]
    assert row[1] == "SOLS"  # Stock
    assert 3 not in row  # Open Date — None, not written
    assert 12 not in row  # Premium — None, not written
    assert row[13] == 1.0  # C (quantity)
    assert row[18] == 86.3  # Exit Price
    assert row[19] == date(2026, 5, 27)  # Close Date


def test_write_trades_rejects_unknown_sheet(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    table = FakeTable(["Stock", "Open Date", "B/S", "C"], [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    with pytest.raises(ValueError, match="Could not find table 'Missing' in the workbook"):
        writer.write_trades(workbook_path, "Missing", [_trade()])

    assert len(table.added_rows) == 0


def test_write_trades_uses_only_the_named_sheet(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    other_table = FakeTable(headers, [])
    target_table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), other_table, app, sheet_name="Other")
    book.sheets[0].list_object_name = None
    book.sheets.append(FakeSheet(target_table, SHEET_NAME, list_object_name=TABLE_NAME))
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert len(target_table.added_rows) == 1
    assert len(other_table.added_rows) == 0


def test_write_trades_rejects_missing_table_on_sheet(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    class EmptySheetApi:
        def ListObjects(self, name: str) -> Any:
            raise KeyError(name)

    table = FakeTable(["Stock", "Open Date", "B/S", "C"], [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    book.sheets[0].api = EmptySheetApi()
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    with pytest.raises(ValueError, match=f"Could not find table '{TABLE_NAME}' in the workbook"):
        writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert len(table.added_rows) == 0


def test_write_trades_finds_sheet_when_listobjects_returns_new_proxy(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    class ProxyTable:
        def __init__(self, table: FakeTable) -> None:
            self._table = table

        def __getattr__(self, name: str) -> Any:
            return getattr(self._table, name)

    class ProxySheetApi:
        def __init__(self, sheet: FakeSheet) -> None:
            self._sheet = sheet

        def ListObjects(self, name: str) -> Any:
            if name != TABLE_NAME or self._sheet.list_object_name != TABLE_NAME:
                raise KeyError(name)
            return ProxyTable(self._sheet._table)

    table = FakeTable(["Stock", "Open Date", "B/S", "C"], [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    book.sheets[0].api = ProxySheetApi(book.sheets[0])
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert len(table.added_rows) == 1


def _make_transient_com_error() -> Exception:
    """Build an exception shaped like the real RPC_E_CALL_REJECTED failure."""
    return pywintypes.com_error(-2147418111, "Call was rejected by callee.", None, None)


class FlakySheets:
    """Iterable that fails with a transient COM error the first N times."""

    def __init__(self, sheets: list[FakeSheet], fail_times: int) -> None:
        self._sheets = sheets
        self._remaining_failures = fail_times

    def __iter__(self) -> Any:
        if self._remaining_failures > 0:
            self._remaining_failures -= 1
            raise _make_transient_com_error()
        return iter(self._sheets)


class FlakyEnumerationSheets:
    """Iterable that raises the secondary TypeError symptom the first N times."""

    def __init__(self, sheets: list[FakeSheet], fail_times: int) -> None:
        self._sheets = sheets
        self._remaining_failures = fail_times

    def __iter__(self) -> Any:
        if self._remaining_failures > 0:
            self._remaining_failures -= 1
            raise TypeError("This object does not support enumeration")
        return iter(self._sheets)


def test_write_trades_retries_transient_com_error_on_sheet_lookup(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    # Fail twice with a transient RPC_E_CALL_REJECTED-style error, then succeed.
    book.sheets = FlakySheets([FakeSheet(table, SHEET_NAME, list_object_name=TABLE_NAME)], fail_times=2)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))
    monkeypatch.setattr(writer, "pywintypes", pywintypes)
    monkeypatch.setattr(writer.time, "sleep", lambda _seconds: None)

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert len(table.added_rows) == 1


def test_write_trades_retries_enumeration_type_error_on_sheet_lookup(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    # Fail with the secondary "does not support enumeration" TypeError, then succeed.
    book.sheets = FlakyEnumerationSheets([FakeSheet(table, SHEET_NAME, list_object_name=TABLE_NAME)], fail_times=1)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))
    monkeypatch.setattr(writer.time, "sleep", lambda _seconds: None)

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade()])

    assert written == 1
    assert len(table.added_rows) == 1


def test_write_trades_raises_clear_error_when_com_never_recovers(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")

    headers = ["Stock", "Open Date", "B/S", "C"]
    table = FakeTable(headers, [])
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    # Always fails — retries should be exhausted and a clear error raised.
    book.sheets = FlakySheets([FakeSheet(table, SHEET_NAME)], fail_times=999)
    app.books.append(book)

    monkeypatch.setattr(writer, "xw", FakeXw(app))
    monkeypatch.setattr(writer, "pywintypes", pywintypes)
    monkeypatch.setattr(writer.time, "sleep", lambda _seconds: None)

    with pytest.raises(writer.ComRetryExhaustedError, match="Excel COM server was busy/unresponsive"):
        writer.write_trades(workbook_path, TABLE_NAME, [_trade()])



FULL_HEADERS = ["Stock", "Stock Symbol", "Open Date", "Exp Date", "Call or Put", "B/S",
                "Stock Price DOC", "DTE", "Current Stock Price", "Break Even Price",
                "Strike Price", "Premium", "C", "Collateral", "(Put) Margin Cash Reserve",
                "(Call) Cost Basis/Share", "Fees", "Exit Price", "Close Date",
                "Profit/Loss", "Days Held", "Return on Capital",
                "Annualized ROR for Options", "Margin Annualized ROR",
                "Status", "Account", "Source"]


def _build_workbook(tmp_path: Path, headers: list[str], rows: list[list[Any]]) -> tuple[Path, FakeTable, FakeBook, FakeApp]:
    workbook_path = tmp_path / "ledger.xlsx"
    workbook_path.write_text("placeholder", encoding="utf-8")
    table = FakeTable(headers, rows)
    app = FakeApp([])
    book = FakeBook(str(workbook_path.resolve()), table, app)
    app.books.append(book)
    return workbook_path, table, book, app


def test_write_trades_converts_stock_cell_to_stocks_data_type(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [_trade(stock="NVDL")])

    assert result.rows_written == 1
    assert result.failed_conversions == []

    sheet = book.sheets[0]
    assert len(sheet.conversion_calls) == 1
    _row_number, column_index, service_id, culture = sheet.conversion_calls[0]
    assert column_index == 1  # Column A ("Stock")
    assert service_id == STOCKS_SERVICE_ID
    assert culture == "en-US"

    row = table.added_rows[0]
    assert row[1] == "NVDL"
    # The workbook's _FV formula resolves the ticker once the entity exists.
    assert row[FULL_HEADERS.index(STOCK_SYMBOL_COLUMN) + 1] == "NVDL"


def test_write_trades_reports_unresolved_conversion_and_keeps_plain_text(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    # Excel accepts the call but cannot resolve the entity (offline / unknown ticker).
    book.sheets[0].stock_resolver = lambda ticker: "#FIELD!"

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [_trade(stock="SPXW")])

    assert result.rows_written == 1
    assert result.failed_conversions == ["SPXW"]
    assert table.added_rows[0][1] == "SPXW"


def test_write_trades_retries_with_prompted_ticker(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    book.sheets[0].stock_resolver = lambda ticker: ticker if ticker == "SPY" else "#FIELD!"

    def prompt(original_ticker: str, trade: CanonicalTrade) -> str | None:
        assert original_ticker == "SPXW"
        assert trade.stock == "SPXW"
        return "SPY"

    result = writer.write_trades_detailed(
        workbook_path,
        TABLE_NAME,
        [_trade(stock="SPXW")],
        ticker_prompt=prompt,
    )

    assert result.rows_written == 1
    assert result.failed_conversions == []
    assert result.conversion_failures == []
    assert len(book.sheets[0].conversion_calls) == 2
    assert table.added_rows[0][1] == "SPY"


def test_write_trades_records_prompt_retry_failure(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    book.sheets[0].stock_resolver = lambda ticker: "#FIELD!"

    result = writer.write_trades_detailed(
        workbook_path,
        TABLE_NAME,
        [_trade(stock="SPXW")],
        ticker_prompt=lambda _original, _trade: "SPY",
    )

    assert result.rows_written == 1
    assert result.failed_conversions == ["SPXW"]
    assert len(result.conversion_failures) == 1
    assert result.conversion_failures[0].input_ticker == "SPXW"
    assert result.conversion_failures[0].attempted_ticker == "SPY"
    assert "could not be resolved" in result.conversion_failures[0].error.lower()
    assert table.added_rows[0][1] == "SPY"


def test_write_trades_survives_conversion_com_error(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    # Older Excel builds raise when the Stocks service is unavailable.
    book.sheets[0].conversion_error = RuntimeError("Stocks data type unavailable")

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [_trade(stock="NVDL")])

    assert result.rows_written == 1
    assert result.failed_conversions == ["NVDL"]
    assert table.added_rows[0][1] == "NVDL"
    assert book.saved is True


def test_write_trades_dedups_using_resolved_stock_symbol_column(
    monkeypatch: Any, tmp_path: Path
) -> None:
    # Column A reads back as the Stocks entity display name, not the ticker.
    existing_rows = [["SPDR S&P 500 ETF Trust", "SPY", 45293, None, "C", "B", None, None,
                      None, None, 450.0, 2.0, 1.0, None, None, None, None, 3.0, 45296,
                      None, None, None, None, None, None, "Fidelity", None]]
    workbook_path, table, _book, app = _build_workbook(tmp_path, FULL_HEADERS, existing_rows)
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    written = writer.write_trades(workbook_path, TABLE_NAME, [_trade(stock="SPY")])

    assert written == 0
    assert len(table.added_rows) == 0


def test_write_trades_second_run_writes_no_rows(monkeypatch: Any, tmp_path: Path) -> None:
    workbook_path, table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    trades = [_trade(stock="SPY")]
    assert writer.write_trades(workbook_path, TABLE_NAME, trades) == 1

    # Rebuild the workbook state as Excel would persist it: Column A now shows the
    # Stocks entity display name and Column B holds the resolved ticker.
    written_row = table.added_rows[0]
    persisted = [written_row.get(index + 1) for index in range(len(FULL_HEADERS))]
    persisted[0] = "SPDR S&P 500 ETF Trust"

    workbook_path2, table2, _book2, app2 = _build_workbook(tmp_path, FULL_HEADERS, [persisted])
    monkeypatch.setattr(writer, "xw", FakeXw(app2))

    assert writer.write_trades(workbook_path2, TABLE_NAME, trades) == 0
    assert len(table2.added_rows) == 0


def test_write_trades_reports_underlying_ticker_for_remapped_display_value(
    monkeypatch: Any, tmp_path: Path
) -> None:
    workbook_path, _table, book, app = _build_workbook(tmp_path, FULL_HEADERS, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))
    book.sheets[0].stock_resolver = lambda ticker: "#FIELD!"

    # Column A holds a remapped display value (UNDERLYING_DISPLAY_MAP), but the
    # warning should name the ticker the user actually imported.
    trade = _trade(stock="S&P 500 INDEX", underlying="SPXW")
    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [trade])

    assert result.failed_conversions == ["SPXW"]


def test_write_trades_restores_plain_text_without_verification_column(
    monkeypatch: Any, tmp_path: Path
) -> None:
    # A workbook without the "Stock Symbol" column offers no way to verify the
    # entity resolved, so the cell must be left as plain text rather than a
    # half-converted entity that later reads back as a display name.
    headers = ["Stock", "Open Date", "B/S", "C"]
    workbook_path, table, book, app = _build_workbook(tmp_path, headers, [])
    monkeypatch.setattr(writer, "xw", FakeXw(app))

    result = writer.write_trades_detailed(workbook_path, TABLE_NAME, [_trade(stock="SPY")])

    assert result.rows_written == 1
    assert result.failed_conversions == ["SPY"]
    assert len(book.sheets[0].conversion_calls) == 1
    assert table.added_rows[0][1] == "SPY"
