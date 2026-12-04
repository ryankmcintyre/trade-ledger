from __future__ import annotations

import csv
import io
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from hashlib import sha256
from typing import Callable, Iterable

from constants import SCHWAB_BROKER_NAME
from trade_ingestion.adapters.fidelity import _normalize_option_symbol
from trade_ingestion.models import ParseResult, RawEvent

TRADE_SECTION = "account trade history"
CASH_SECTION = "cash balance"
DATE_TIME_FORMATS = (
    "%m/%d/%Y %H:%M:%S",
    "%m/%d/%y %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
    "%m/%d/%Y %H:%M",
    "%m/%d/%y %H:%M",
    "%Y-%m-%d %H:%M",
    "%d-%b-%y %H:%M:%S",
    "%d-%b-%Y %H:%M:%S",
    "%d-%b-%y %H:%M",
    "%d-%b-%Y %H:%M",
)
DATE_FORMATS = ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%b %d %Y", "%b %d, %Y")
TIME_FORMATS = ("%H:%M:%S", "%H:%M", "%I:%M:%S %p", "%I:%M %p")
OPTION_DATE_FORMATS = (
    "%m/%d/%Y",
    "%m/%d/%y",
    "%Y-%m-%d",
    "%b %d %Y",
    "%b %d %y",
    "%d %b %Y",
    "%d %b %y",
    "%d-%b-%Y",
    "%d-%b-%y",
)

TRADE_REQUIRED_COLUMNS = ("execution time", "side", "position effect", "quantity", "symbol", "price")
CASH_REQUIRED_COLUMNS = ("date", "type", "description")
KNOWN_SECTIONS = ("account trade history", "cash balance")
STATEMENT_SECTIONS = frozenset(
    {
        "account balance",
        "account info",
        "account summary",
        "account trade history",
        "cash balance",
        "equities",
        "exchange traded products",
        "futures",
        "forex",
        "mutual funds",
        "options",
        "profit loss",
        "securities",
        "stock buying power",
    }
)
FLOAT_RE = r"[+-]?(?:\d+(?:,\d{3})*(?:\.\d+)?|\.\d+)"


class SchwabParseError(ValueError):
    pass


@dataclass(slots=True)
class _TradeFill:
    row_number: int
    event: RawEvent
    reference: str
    raw_quantity: float
    source_execution_time: datetime
    source_has_seconds: bool


@dataclass(slots=True)
class _CashRecord:
    row_number: int
    execution_time: datetime
    side: str
    quantity: float
    symbol: str
    price: float
    fees: float
    reference: str
    key: tuple[object, ...]
    description: str
    signed_fees: float


def parse_schwab_csv_detailed(
    content: str,
    symbol_prompt: Callable[[str, str], str | None] | None = None,
    account: str | None = None,
) -> ParseResult:
    """Parse a thinkorswim Account Statement export.

    Account Trade History is the sole source of fills. Cash Balance Type=TRD
    records are used only to attach verified commissions and fees.
    """
    del symbol_prompt
    rows = list(csv.reader(io.StringIO(content)))
    trade_rows = _locate_section(rows, TRADE_SECTION)
    cash_rows = _locate_section(rows, CASH_SECTION)
    _validate_section_headers(rows, trade_rows, TRADE_SECTION, TRADE_REQUIRED_COLUMNS)
    _validate_section_headers(rows, cash_rows, CASH_SECTION, CASH_REQUIRED_COLUMNS)

    resolved_account = account if account is not None else SCHWAB_BROKER_NAME
    trade_fills, trade_warnings = _parse_trade_rows(rows, trade_rows, resolved_account)
    fee_records, fee_warnings = _parse_cash_rows(rows, cash_rows)
    trade_warnings.extend(_correlate_fees(trade_fills, fee_records))
    trade_warnings.extend(_unresolved_ordering_warnings(trade_fills))
    _assign_fill_identities(trade_fills, resolved_account)
    return ParseResult(
        events=[fill.event for fill in trade_fills],
        warnings=trade_warnings + fee_warnings,
    )


def parse_schwab_csv(
    content: str,
    symbol_prompt: Callable[[str, str], str | None] | None = None,
    account: str | None = None,
) -> list[RawEvent]:
    return parse_schwab_csv_detailed(content, symbol_prompt, account).events


def _locate_section(rows: list[list[str]], section: str) -> tuple[int, int] | None:
    normalized = section.casefold()
    for index, row in enumerate(rows):
        joined = " ".join(cell.strip() for cell in row if cell.strip()).casefold()
        if joined == normalized or joined.startswith(f"{normalized}:"):
            header_index = next(
                (
                    candidate
                    for candidate in range(index + 1, len(rows))
                    if any(cell.strip() for cell in rows[candidate])
                ),
                None,
            )
            if header_index is None:
                raise SchwabParseError(f"Missing {section.title()} header row")
            end = len(rows)
            for candidate in range(header_index + 1, len(rows)):
                candidate_text = " ".join(cell.strip() for cell in rows[candidate]).strip().casefold()
                if _is_section_heading(rows, candidate, candidate_text):
                    end = candidate
                    break
            return header_index, end
    return None


def _validate_section_headers(
    rows: list[list[str]],
    bounds: tuple[int, int] | None,
    section: str,
    required: Iterable[str],
) -> None:
    if bounds is None:
        raise SchwabParseError(f"Could not locate {section.title()} section")
    header = _normalize_header(rows[bounds[0]])
    aliases = {
        "execution time": {"exec time", "execution time", "trade time", "time", "datetime"},
        "position effect": {"pos effect", "position effect", "effect"},
        "quantity": {"qty", "quantity"},
        "symbol": {"symbol", "underlying"},
        "price": {"price", "execution price", "fill price"},
        "side": {"side"},
        "date": {"date"},
        "type": {"type"},
        "description": {"description", "transaction description", "details"},
    }
    missing = [
        name for name in required if not header.intersection(aliases[name])
    ]
    if missing:
        raise SchwabParseError(
            f"Missing required Schwab field(s) in {section.title()}: {', '.join(missing)}"
        )


def _is_section_heading(
    rows: list[list[str]], index: int, candidate: str
) -> bool:
    normalized = re.sub(r"[\s,:_-]+$", "", candidate.strip().casefold())
    if normalized in STATEMENT_SECTIONS:
        return True
    populated = [cell.strip() for cell in rows[index] if cell.strip()]
    if len(populated) != 1:
        return False
    for following in rows[index + 1 :]:
        if not any(cell.strip() for cell in following):
            continue
        following_populated = [cell.strip() for cell in following if cell.strip()]
        return len(following_populated) >= 2
    return False


def _normalize_header(row: list[str]) -> set[str]:
    return {_normalize_label(cell) for cell in row if cell.strip()}


def _normalize_label(value: str) -> str:
    return " ".join(value.replace("\ufeff", "").strip().lower().replace("_", " ").split())


def _column_map(row: list[str]) -> dict[str, int]:
    return {_normalize_label(value): index for index, value in enumerate(row) if value.strip()}


def _get(
    row: list[str],
    columns: dict[str, int],
    names: tuple[str, ...],
) -> str:
    for name in names:
        index = columns.get(name)
        if index is not None and index < len(row):
            value = row[index].strip()
            if value:
                return value
    return ""


def _parse_trade_rows(
    rows: list[list[str]], bounds: tuple[int, int], account: str
) -> tuple[list[_TradeFill], list[str]]:
    header_index, end = bounds
    columns = _column_map(rows[header_index])
    fills: list[_TradeFill] = []
    warnings: list[str] = []
    for row_number, row in enumerate(rows[header_index + 1 : end], start=header_index + 2):
        if not any(cell.strip() for cell in row):
            continue
        if _is_lifecycle_row(row):
            warnings.append(
                f"Account Trade History row {row_number} is an assignment, exercise, or expiration "
                "and was ignored pending manual reconciliation"
            )
            continue
        try:
            fills.append(_parse_trade_row(row, columns, row_number, account))
        except (ValueError, TypeError) as exc:
            raise SchwabParseError(
                f"Malformed Account Trade History row {row_number}: {exc}"
            ) from exc
    return fills, warnings


def _is_lifecycle_row(row: list[str]) -> bool:
    normalized = " ".join(cell.strip().upper() for cell in row if cell.strip())
    return bool(
        re.search(r"\b(?:ASSIGNED|ASSIGNMENT|EXERCISED|EXERCISE|EXPIRED|EXPIRATION)\b", normalized)
    )


def _parse_trade_row(
    row: list[str],
    columns: dict[str, int],
    row_number: int,
    account: str,
) -> _TradeFill:
    date_text = _get(row, columns, ("exec date", "execution date", "trade date", "date"))
    time_text = _get(row, columns, ("exec time", "execution time", "trade time", "time", "datetime"))
    execution_time = _parse_datetime(date_text, time_text)
    side_text = _get(row, columns, ("side",))
    effect_text = _get(row, columns, ("pos effect", "position effect", "effect"))
    side_action = _parse_side(side_text)
    position_effect = _parse_effect(effect_text)

    symbol_text = _get(row, columns, ("symbol", "underlying"))
    expiration_text = _get(row, columns, ("exp", "expiration", "expiration date"))
    strike_text = _get(row, columns, ("strike", "strike price"))
    option_type_text = _get(row, columns, ("type", "call/put", "put/call"))
    instrument = _parse_instrument(symbol_text, expiration_text, strike_text, option_type_text)

    if instrument["exp_date"] is None:
        side = "S" if position_effect == "OPEN" and side_action == "SELL" else (
            "S" if position_effect == "CLOSE" and side_action == "BUY" else "C"
        )
    else:
        side = "S" if (
            (position_effect == "OPEN" and side_action == "SELL")
            or (position_effect == "CLOSE" and side_action == "BUY")
        ) else "B"

    raw_quantity = abs(_parse_float(_get(row, columns, ("qty", "quantity"))))
    if raw_quantity == 0:
        raise SchwabParseError("quantity must be non-zero")
    quantity = raw_quantity if instrument["exp_date"] is not None else raw_quantity / 100.0
    price = _parse_float(_get(row, columns, ("price", "execution price", "fill price")))
    reference = _get(
        row,
        columns,
        ("exec id", "execution id", "fill id", "trade id", "order #", "order id", "ref #"),
    )

    event = RawEvent(
        lot_id="",
        broker=SCHWAB_BROKER_NAME,
        account=account,
        underlying=str(instrument["underlying"]),
        symbol=str(instrument["symbol"]),
        trade_date=execution_time.date(),
        exp_date=instrument["exp_date"],
        call_or_put=instrument["call_or_put"],
        side=side,
        strike=instrument["strike"],
        stock_price=None,
        premium=price,
        quantity=quantity,
        fees=None,
        effect=position_effect,
        execution_time=execution_time,
        execution_order=row_number,
    )
    source_has_seconds = bool(
        re.search(r"\b\d{1,2}:\d{2}:\d{2}\b", f"{date_text} {time_text}")
    )
    return _TradeFill(
        row_number,
        event,
        reference,
        raw_quantity,
        execution_time,
        source_has_seconds,
    )


def _parse_instrument(
    symbol: str, expiration: str, strike: str, option_type: str
) -> dict[str, object]:
    option_marker = (option_type or "").strip().upper()
    option_types = {"C", "CALL", "P", "PUT", "OPTION"}
    equity_types = {"", "STOCK", "ETF", "EQUITY", "EQUITIES"}

    if option_marker in option_types and _looks_like_full_option(symbol):
        return _normalize_full_option_symbol(symbol)
    if option_marker in option_types or expiration or strike:
        if not expiration or not strike:
            raise SchwabParseError(
                "option row requires both expiration and strike (or a full option symbol)"
            )
        normalized_type = (
            _normalize_option_letter(option_marker)
            if option_marker in {"C", "CALL", "P", "PUT"}
            else _option_letter_from_symbol(symbol)
        )
        exp_date = _parse_option_date(expiration)
        strike_value = _parse_float(strike)
        candidate = (
            f"{symbol.strip().upper()} {exp_date.strftime('%m/%d/%Y')} "
            f"{strike_value:g} {normalized_type}"
        )
        return _normalize_option_symbol(candidate)

    if _looks_like_full_option(symbol):
        return _normalize_full_option_symbol(symbol)
    if option_marker not in equity_types:
        raise SchwabParseError(f"unsupported instrument type {option_type!r}")

    normalized_symbol = symbol.strip().upper()
    if not normalized_symbol:
        raise SchwabParseError("symbol is blank")
    return {
        "underlying": normalized_symbol,
        "symbol": normalized_symbol,
        "exp_date": None,
        "call_or_put": None,
        "strike": None,
    }


def _looks_like_full_option(symbol: str) -> bool:
    normalized = symbol.strip().upper()
    return bool(
        re.search(r"\d{6}[CP]\d{8}$", normalized)
        or re.search(r"\b\d{1,2}/\d{1,2}/\d{2,4}\b.*\b[CP]\b", normalized)
        or re.search(r"\b(?:CALL|PUT)\b", normalized)
    )


def _normalize_full_option_symbol(symbol: str) -> dict[str, object]:
    full_option = re.sub(
        r"\s+(CALL|PUT)$",
        lambda match: f" {match.group(1)[0]}",
        symbol.strip().upper(),
    )
    return _normalize_option_symbol(full_option)


def _option_letter_from_symbol(symbol: str) -> str:
    upper = symbol.strip().upper()
    match = re.search(r"(?:CALL|PUT)\b", upper)
    if match:
        return match.group(0)[0]
    match = re.search(r"\d{6}([CP])\d{8}$", upper)
    if match:
        return match.group(1)
    raise SchwabParseError(
        f"option row with Type 'Option' requires CALL/PUT in symbol or full OCC symbol: {symbol!r}"
    )


def _normalize_option_letter(value: str) -> str:
    normalized = value.strip().upper()
    if normalized in {"C", "CALL"}:
        return "C"
    if normalized in {"P", "PUT"}:
        return "P"
    raise SchwabParseError(f"unsupported option type {value!r}")


def _parse_datetime(date_text: str, time_text: str) -> datetime:
    value = " ".join(part.strip() for part in (date_text, time_text) if part.strip())
    if date_text and date_text == time_text:
        value = date_text
    for fmt in DATE_TIME_FORMATS:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    if not date_text:
        raise SchwabParseError(f"unsupported execution timestamp {time_text!r}")
    parsed_date = _parse_date(date_text)
    parsed_time = datetime.min.time()
    if time_text:
        for fmt in TIME_FORMATS:
            try:
                parsed_time = datetime.strptime(time_text, fmt).time()
                break
            except ValueError:
                continue
        else:
            raise SchwabParseError(f"unsupported execution time {time_text!r}")
    return datetime.combine(parsed_date, parsed_time)


def _parse_date(value: str) -> date:
    cleaned = value.strip().replace("\ufeff", "")
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            pass
    raise SchwabParseError(f"unsupported date {value!r}")


def _parse_option_date(value: str) -> date:
    cleaned = re.sub(r"\s+", " ", value.strip())
    for fmt in OPTION_DATE_FORMATS:
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    raise SchwabParseError(f"unsupported option expiration {value!r}")


def _parse_side(value: str) -> str:
    normalized = value.strip().upper().replace(".", "")
    if normalized in {"BUY", "BOT", "B"}:
        return "BUY"
    if normalized in {"SELL", "SOLD", "SLD", "S"}:
        return "SELL"
    raise SchwabParseError(f"unsupported Side {value!r}")


def _parse_effect(value: str) -> str:
    normalized = " ".join(value.strip().upper().split())
    if normalized in {"TO OPEN", "OPEN", "OPENING"}:
        return "OPEN"
    if normalized in {"TO CLOSE", "CLOSE", "CLOSING"}:
        return "CLOSE"
    raise SchwabParseError(f"unsupported Pos Effect {value!r}")


def _parse_float(value: str) -> float:
    cleaned = value.replace("$", "").replace(",", "").strip().replace("(", "-").replace(")", "")
    if not cleaned:
        raise SchwabParseError("numeric value is blank")
    try:
        return float(cleaned)
    except ValueError as exc:
        raise SchwabParseError(f"invalid numeric value {value!r}") from exc


def _parse_cash_rows(
    rows: list[list[str]], bounds: tuple[int, int]
) -> tuple[list[_CashRecord], list[str]]:
    header_index, end = bounds
    columns = _column_map(rows[header_index])
    records: list[_CashRecord] = []
    warnings: list[str] = []
    cash_rows = rows[header_index + 1 : end]
    for offset, row in enumerate(cash_rows):
        row_number = header_index + offset + 2
        if not any(cell.strip() for cell in row):
            continue
        if _get(row, columns, ("type",)).strip().upper() != "TRD":
            continue
        try:
            previous_balance = _previous_available_balance(
                cash_rows, columns, offset
            )
            records.append(_parse_cash_row(row, columns, row_number, previous_balance))
        except (ValueError, TypeError) as exc:
            warnings.append(f"Cash Balance TRD row {row_number} could not be reconciled: {exc}")
    return records, warnings


def _parse_cash_row(
    row: list[str],
    columns: dict[str, int],
    row_number: int,
    previous_balance: float | None,
) -> _CashRecord:
    date_text = _get(row, columns, ("date",))
    time_text = _get(row, columns, ("time",))
    execution_time = _parse_datetime(date_text, time_text)
    description = _get(row, columns, ("description", "transaction description", "details"))
    side = _description_side(description)
    quantity = _description_quantity(description)
    price = _parse_optional_float(_get(row, columns, ("price", "net price"))) or _description_price(
        description
    )
    symbol = _get(row, columns, ("symbol", "underlying")) or _description_symbol(description)
    contract_key = _description_contract_key(description, symbol)
    commission_text = _get(
        row, columns, ("commissions & fees", "commission & fees", "commission")
    )
    misc_fee_text = _get(row, columns, ("misc fees", "misc fee", "fees"))
    commission = _parse_fee(commission_text)
    misc_fees = _parse_fee(misc_fee_text)
    signed_fees = commission + misc_fees
    expected_fee = abs(commission) + abs(misc_fees)
    amount_text = _get(row, columns, ("amount", "cash amount", "net cash"))
    balance = _parse_optional_float(
        _get(row, columns, ("balance", "cash balance", "running balance"))
    )
    if amount_text:
        amount = _parse_float(amount_text)
        gross = (-quantity if side == "BUY" else quantity) * price
        multiplier = 100.0 if _description_looks_like_option(description, symbol) else 1.0
        if abs(gross * multiplier - amount) > 0.005:
            raise SchwabParseError(
                "AMOUNT does not reconcile to signed gross trade value"
            )
        if balance is not None and previous_balance is not None:
            balance_delta = balance - previous_balance
            expected_delta = amount + signed_fees
            if abs(balance_delta - expected_delta) > 0.005:
                if commission_text or misc_fee_text:
                    raise SchwabParseError(
                        "reported fees do not reconcile to the running balance delta"
                    )
                inferred_fees = balance_delta - amount
                if abs(inferred_fees) <= 0.005:
                    signed_fees = 0.0
                else:
                    raise SchwabParseError(
                        "blank fees do not reconcile to the running balance delta"
                    )
        elif not commission_text and not misc_fee_text:
            raise SchwabParseError("commission and fee values are blank without a balance check")
    elif not commission_text and not misc_fee_text:
        raise SchwabParseError("commission, fee, and amount values are blank")
    key = (
        execution_time.replace(second=0, microsecond=0),
        side,
        quantity,
        price,
        contract_key,
    )
    return _CashRecord(
        row_number,
        execution_time,
        side,
        quantity,
        symbol,
        price,
        expected_fee,
        _get(row, columns, ("ref #", "reference #", "reference number", "transaction id")),
        key,
        description,
        signed_fees,
    )


def _previous_available_balance(
    rows: list[list[str]], columns: dict[str, int], end: int
) -> float | None:
    for row in reversed(rows[:end]):
        if not any(cell.strip() for cell in row):
            continue
        value = _get(row, columns, ("balance", "cash balance", "running balance"))
        if not value:
            return None
        try:
            return _parse_float(value)
        except SchwabParseError:
            return None
    return None


def _parse_fee(value: str) -> float:
    if not value:
        return 0.0
    if value.strip() in {"--", "-"}:
        return 0.0
    return _parse_float(value)


def _parse_optional_float(value: str) -> float | None:
    return _parse_float(value) if value else None


def _description_side(description: str) -> str:
    normalized = description.upper()
    if re.search(r"\b(BOT|BOUGHT|BUY)\b", normalized):
        return "BUY"
    if re.search(r"\b(SOLD|SELL|SLD)\b", normalized):
        return "SELL"
    raise SchwabParseError("could not determine side from description")


def _description_quantity(description: str) -> float:
    match = re.search(rf"\b(?:BOT|BOUGHT|BUY|SOLD|SELL|SLD)\s+({FLOAT_RE})", description, re.I)
    if not match:
        raise SchwabParseError("could not determine quantity from description")
    return abs(_parse_float(match.group(1)))


def _description_price(description: str) -> float:
    match = re.search(rf"(?:@\s*|PRICE\s+)\$?({FLOAT_RE})", description, re.I)
    if not match:
        raise SchwabParseError("could not determine price from description")
    return _parse_float(match.group(1))


def _description_symbol(description: str) -> str:
    text = re.sub(rf"\b(?:BOT|BOUGHT|BUY|SOLD|SELL|SLD)\s+{FLOAT_RE}\s*", "", description, flags=re.I)
    contract = re.split(r"\s+@\s*", text, maxsplit=1)[0].strip()
    match = re.match(r"([A-Z0-9.]+)", contract, re.I)
    if not match:
        raise SchwabParseError("could not determine symbol from description")
    return match.group(1).upper()


def _description_contract_key(description: str, symbol: str) -> str:
    occ_match = re.search(
        r"(?P<underlying>[A-Z.]+)\s+(?P<occ>\d{6}[CP]\d{8})",
        description.upper(),
    )
    if occ_match:
        return str(_normalize_option_symbol(
            f"{occ_match.group('underlying')} {occ_match.group('occ')}"
        )["symbol"])

    expiration_pattern = (
        r"(?:\d{1,2}/\d{1,2}/\d{2,4}|\d{1,2}-[A-Z]{3}-\d{2,4}|"
        r"\d{1,2}\s+[A-Z]{3}\s+\d{2,4}|[A-Z]{3}\s+\d{1,2}\s+\d{2,4})"
    )
    option_match = re.search(
        rf"\b(?P<underlying>[A-Z.]+)\s+(?:(?:100|\(WEEKLYS\))\s+){{0,2}}"
        rf"(?P<exp>{expiration_pattern})\s+"
        rf"(?P<strike>{FLOAT_RE})\s+(?P<cp>CALL|PUT)\b",
        description.upper(),
    )
    if option_match:
        exp_date = _parse_option_date(option_match.group("exp").title())
        cp = option_match.group("cp")[0]
        strike = _parse_float(option_match.group("strike"))
        return (
            f"{option_match.group('underlying')} {exp_date.strftime('%y%m%d')}"
            f"{cp}{int(round(strike * 1000)):08d}"
        )

    symbol_match = re.match(r"([A-Z0-9.]+)", symbol.strip().upper())
    if not symbol_match:
        raise SchwabParseError("could not normalize cash contract")
    normalized = symbol_match.group(1)
    if re.search(r"\b(?:CALL|PUT)\b", description.upper()):
        raise SchwabParseError("could not parse full option contract from description")
    return normalized


def _description_looks_like_option(description: str, symbol: str) -> bool:
    text = f"{description} {symbol}".upper()
    return bool(re.search(r"\b(?:CALL|PUT)\b|\s\d{6}[CP]\d", text))


def _correlate_fees(fills: list[_TradeFill], records: list[_CashRecord]) -> list[str]:
    fill_groups: dict[tuple[object, ...], list[_TradeFill]] = defaultdict(list)
    for fill in fills:
        fill_groups[_trade_match_key(fill)].append(fill)

    warnings: list[str] = []
    available_records = {id(record): record for record in records}
    for key, matched_fills in fill_groups.items():
        candidates = [
            record
            for record in available_records.values()
            if record.key == key
        ]
        if not candidates:
            if any(record.key[:4] == key[:4] for record in records):
                warnings.extend(
                    f"Account Trade History row {fill.row_number} had no unambiguous Cash Balance fee"
                    for fill in matched_fills
                )
            continue
        if len(candidates) != len(matched_fills):
            warnings.extend(
                f"Cash Balance TRD row {record.row_number} is ambiguous for {len(matched_fills)} fill(s)"
                for record in candidates
            )
            warnings.extend(
                f"Account Trade History row {fill.row_number} had no unambiguous Cash Balance fee"
                for fill in matched_fills
            )
            continue
        fee_values = {round(record.fees, 8) for record in candidates}
        if len(fee_values) != 1 and len(candidates) > 1:
            warnings.extend(
                f"Cash Balance TRD row {record.row_number} is ambiguous among identical fills"
                for record in candidates
            )
            continue
        for fill, record in zip(matched_fills, candidates):
            fill.event.fees = record.fees
            available_records.pop(id(record), None)
            if (
                not fill.source_has_seconds
                and fill.source_execution_time.replace(second=0, microsecond=0)
                == record.execution_time.replace(second=0, microsecond=0)
            ):
                fill.event.execution_time = record.execution_time

    for record in available_records.values():
        warnings.append(
            f"Cash Balance TRD row {record.row_number} had no unambiguous Account Trade History fill"
        )
    for key, matched_fills in fill_groups.items():
        if not any(fill.event.fees is not None for fill in matched_fills):
            continue
        unmatched = [fill for fill in matched_fills if fill.event.fees is None]
        for fill in unmatched:
            warnings.append(
                f"Account Trade History row {fill.row_number} had no unambiguous Cash Balance fee"
            )
    return warnings


def _trade_match_key(fill: _TradeFill) -> tuple[object, ...]:
    event = fill.event
    return (
        fill.source_execution_time.replace(
            second=0, microsecond=0
        ),
        "BUY" if (event.effect == "OPEN" and event.side in {"B", "C"})
        or (event.effect == "CLOSE" and event.side == "S")
        else "SELL",
        fill.raw_quantity,
        event.premium,
        event.symbol,
    )


def _unresolved_ordering_warnings(fills: list[_TradeFill]) -> list[str]:
    grouped: dict[tuple[str, str, datetime], list[_TradeFill]] = defaultdict(list)
    for fill in fills:
        minute = fill.source_execution_time.replace(second=0, microsecond=0)
        grouped[(fill.event.account, fill.event.symbol, minute)].append(fill)
    warnings: list[str] = []
    for grouped_fills in grouped.values():
        if len(grouped_fills) < 2 or len({fill.event.effect for fill in grouped_fills}) < 2:
            continue
        unresolved = [
            fill
            for fill in grouped_fills
            if fill.event.execution_time == fill.source_execution_time
            and not fill.source_has_seconds
        ]
        if unresolved:
            rows = ", ".join(str(fill.row_number) for fill in unresolved)
            warnings.append(
                f"Account Trade History rows {rows} share a minute with OPEN/CLOSE activity "
                "and lack unambiguous cash seconds; FIFO order is not established"
            )
    return warnings


def _assign_fill_identities(fills: list[_TradeFill], account: str) -> None:
    occurrences: dict[tuple[object, ...], int] = defaultdict(int)
    for fill in fills:
        event = fill.event
        base = (
            account,
            fill.source_execution_time.isoformat(),
            event.effect,
            event.side,
            event.symbol,
            f"{event.quantity:.8f}",
            f"{event.premium:.8f}" if event.premium is not None else "",
            fill.reference,
        )
        occurrences[base] += 1
        payload = "|".join(str(part) for part in (*base, occurrences[base]))
        event.lot_id = f"schwab-{sha256(payload.encode('utf-8')).hexdigest()[:20]}"
