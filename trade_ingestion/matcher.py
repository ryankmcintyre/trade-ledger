from __future__ import annotations

from collections import defaultdict, deque
from dataclasses import dataclass
from datetime import date, datetime, time
from typing import Deque

from constants import COMMON_STOCK_SIDE, SHORT_SIDE, UNDERLYING_DISPLAY_MAP
from trade_ingestion.models import CanonicalTrade, OpenLot, RawEvent, canonical_close_event_id

MATCH_EPSILON = 1e-9
STATUS_OPEN = "Open"
STATUS_CLOSED = "Closed"
STATUS_ASSIGNED = "Assigned"
STATUS_EXERCISED = "Exercised"
STATUS_EXPIRED = "Expired"


@dataclass(slots=True)
class MatchResult:
    trades: list[CanonicalTrade]
    skipped_duplicates: int
    open_positions: int


def match_trades(events: list[RawEvent]) -> list[CanonicalTrade]:
    return match_trades_with_summary(events).trades


def match_trades_with_summary(events: list[RawEvent]) -> MatchResult:
    aggregated = _pre_aggregate(events)
    open_lots: dict[tuple[str, str, str], Deque[OpenLot]] = defaultdict(deque)
    results: list[CanonicalTrade] = []
    open_positions = 0

    # TODO: Closes are matched FIFO within (account, symbol, side) due to missing broker open-lot references.
    for event in sorted(aggregated, key=_event_sort_key):
        if event.effect == "OPEN":
            key = (event.account, event.symbol, event.side or "")
            open_lots[key].append(
                OpenLot(
                    event=event,
                    remaining_quantity=event.quantity,
                    remaining_fees=event.fees,
                )
            )
            continue

        remaining_close_quantity = event.quantity
        close_fee_rate = (event.fees or 0.0) / event.quantity if event.quantity else 0.0
        lots = None
        for key in _matching_open_lot_keys(event):
            if open_lots[key]:
                lots = open_lots[key]
                break

        while remaining_close_quantity > MATCH_EPSILON and lots:
            lot = lots[0]
            matched_quantity = min(lot.remaining_quantity, remaining_close_quantity)
            open_fee_share = _allocate_fee(lot.remaining_fees, lot.remaining_quantity, matched_quantity)
            close_fee_share = close_fee_rate * matched_quantity
            total_fee = (open_fee_share or 0.0) + close_fee_share
            trade = _make_trade(
                lot=lot,
                quantity=matched_quantity,
                fees=total_fee if total_fee > 0.0 else None,
                exit_price=_resolve_close_exit_price(event),
                close_date=_resolve_close_date(event),
                split_suffix=None,
                status=_resolve_trade_status(event.effect, is_open=False),
                close_event_id=canonical_close_event_id(event.lot_id),
            )
            results.append(trade)

            lot.remaining_quantity -= matched_quantity
            lot.remaining_fees = (lot.remaining_fees or 0.0) - (open_fee_share or 0.0)
            remaining_close_quantity -= matched_quantity

            if lot.remaining_quantity <= MATCH_EPSILON:
                lots.popleft()

        # Orphan close: no matching open lot — write as close-only row
        if remaining_close_quantity > MATCH_EPSILON:
            close_fees = close_fee_rate * remaining_close_quantity
            trade = _make_orphan_close(
                event,
                remaining_close_quantity,
                close_fees if close_fees > 0.0 else None,
                status=_resolve_trade_status(event.effect, is_open=False),
            )
            results.append(trade)

    for lots in open_lots.values():
        for lot in lots:
            if lot.remaining_quantity <= MATCH_EPSILON:
                continue
            open_positions += 1
            lot.split_index += 1
            trade = _make_trade(
                lot=lot,
                quantity=lot.remaining_quantity,
                fees=lot.remaining_fees if (lot.remaining_fees or 0.0) > 0.0 else None,
                exit_price=None,
                close_date=None,
                split_suffix=f"open-{lot.split_index}" if lot.remaining_quantity != lot.event.quantity else None,
                status=STATUS_OPEN,
            )
            results.append(trade)

    return MatchResult(
        trades=results,
        skipped_duplicates=0,
        open_positions=open_positions,
    )


def _pre_aggregate(events: list[RawEvent]) -> list[RawEvent]:
    """Merge same-day, same-symbol, same-side, same-effect events with weighted-average pricing."""
    ordered_events = [event for event in events if event.execution_order is not None]
    aggregateable_events = [event for event in events if event.execution_order is None]
    groups: dict[tuple[str, str, str, str, date], list[RawEvent]] = defaultdict(list)
    for event in aggregateable_events:
        key = (event.account, event.symbol, event.side, event.effect, event.trade_date)
        groups[key].append(event)

    aggregated: list[RawEvent] = []
    for group_events in groups.values():
        if len(group_events) == 1:
            aggregated.append(group_events[0])
            continue

        total_qty = sum(e.quantity for e in group_events)
        # Weighted average premium
        premiums_with_qty = [(e.premium or 0.0, e.quantity) for e in group_events]
        total_premium_value = sum(p * q for p, q in premiums_with_qty)
        avg_premium = None if any(e.premium is None for e in group_events) else (total_premium_value / total_qty if total_qty > 0 else None)
        # Round to avoid floating point noise
        if avg_premium is not None:
            avg_premium = round(avg_premium, 10)

        # Sum fees (only non-None)
        fee_values = [e.fees for e in group_events if e.fees is not None]
        total_fees = sum(fee_values) if fee_values else None

        base = group_events[0]
        merged_lot_id = "|".join(e.lot_id for e in group_events)
        aggregated.append(RawEvent(
            lot_id=merged_lot_id,
            broker=base.broker,
            account=base.account,
            underlying=base.underlying,
            symbol=base.symbol,
            trade_date=base.trade_date,
            exp_date=base.exp_date,
            call_or_put=base.call_or_put,
            side=base.side,
            strike=base.strike,
            stock_price=base.stock_price,
            premium=avg_premium,
            quantity=total_qty,
            fees=total_fees,
            effect=base.effect,
        ))
    return aggregated + ordered_events


def _event_sort_key(event: RawEvent) -> tuple[datetime, int, int, str]:
    if event.execution_order is not None:
        execution_time = event.execution_time or datetime.combine(event.trade_date, time.min)
        return execution_time, 0, event.execution_order, event.lot_id
    return (
        datetime.combine(event.trade_date, time.min),
        0 if event.effect == "OPEN" else 1,
        0,
        event.lot_id,
    )


def _matching_open_lot_keys(event: RawEvent) -> tuple[tuple[str, str, str], ...]:
    if event.effect in {"ASSIGNED", "EXERCISED", "EXPIRED"} or event.side in {None, ""}:
        # TODO: Lifecycle events do not carry side information, so we try the long open-lot queue
        # TODO: before the short queue as a conservative default until broker data disambiguates it.
        return (
            (event.account, event.symbol, "B"),
            (event.account, event.symbol, "S"),
        )
    return ((event.account, event.symbol, event.side),)


def _allocate_fee(total_fee: float | None, quantity_pool: float, quantity_slice: float) -> float | None:
    if total_fee is None:
        return None
    if quantity_pool <= MATCH_EPSILON:
        return None
    return total_fee * (quantity_slice / quantity_pool)


def _resolve_stock(underlying: str) -> str:
    """Resolve underlying ticker to Column A display value."""
    return UNDERLYING_DISPLAY_MAP.get(underlying, underlying)


def _resolve_trade_status(effect: str | None, *, is_open: bool) -> str:
    normalized = (effect or "").strip().upper()

    if normalized in {"ASSIGNED", "ASSIGN", "ASSIGNMENT"}:
        return STATUS_ASSIGNED
    if normalized in {"EXERCISED", "EXERCISE", "EXERCISENOTICE", "EXERCISE_NOTICE"}:
        return STATUS_EXERCISED
    if normalized in {"EXPIRED", "EXPIRE", "EXPIRATION", "EXPIRATIONNOTICE", "EXPIRATION_NOTICE"}:
        return STATUS_EXPIRED
    if normalized in {"OPEN", "OPENING", "BUY", "BUY_TO_OPEN"}:
        return STATUS_OPEN
    if normalized in {"CLOSE", "CLOSING", "SELL", "SELL_TO_CLOSE"}:
        return STATUS_CLOSED

    if normalized.startswith("ASSIGN"):
        return STATUS_ASSIGNED
    if normalized.startswith("EXERCISE"):
        return STATUS_EXERCISED
    if normalized.startswith("EXPIRE"):
        return STATUS_EXPIRED
    if normalized.startswith("OPEN"):
        return STATUS_OPEN
    if normalized.startswith("CLOSE"):
        return STATUS_CLOSED

    return STATUS_OPEN if is_open else STATUS_CLOSED


def _resolve_close_exit_price(event: RawEvent) -> float | None:
    if _resolve_trade_status(event.effect, is_open=False) == STATUS_EXPIRED:
        return 0.0
    return event.premium


def _resolve_close_date(event: RawEvent) -> date | None:
    if _resolve_trade_status(event.effect, is_open=False) == STATUS_EXPIRED:
        return event.exp_date or event.trade_date
    return event.trade_date


def _canonical_position(event: RawEvent, quantity: float) -> tuple[str | None, float]:
    if event.side == SHORT_SIDE and event.call_or_put is None and event.exp_date is None:
        return COMMON_STOCK_SIDE, -quantity
    return event.side, quantity


def _make_trade(
    *,
    lot: OpenLot,
    quantity: float,
    fees: float | None,
    exit_price: float | None,
    close_date: date | None,
    split_suffix: str | None,
    status: str | None,
    close_event_id: str | None = None,
) -> CanonicalTrade:
    lot_id = lot.event.lot_id if split_suffix is None else f"{lot.event.lot_id}:{split_suffix}"
    side, quantity = _canonical_position(lot.event, quantity)
    return CanonicalTrade(
        lot_id=lot_id,
        trade_id="",
        underlying=lot.event.underlying,
        symbol=lot.event.symbol,
        open_date=lot.event.trade_date,
        exp_date=lot.event.exp_date,
        call_or_put=lot.event.call_or_put,
        side=side,
        strike=lot.event.strike,
        stock_price_open=lot.event.stock_price,
        premium=lot.event.premium,
        quantity=quantity,
        fees=fees,
        exit_price=exit_price,
        close_date=close_date,
        account=lot.event.account,
        stock=_resolve_stock(lot.event.underlying),
        status=status,
        close_event_id=close_event_id,
    )


def _make_orphan_close(event: RawEvent, quantity: float, fees: float | None, *, status: str | None) -> CanonicalTrade:
    """Create a close-only row for sells without a matching open in the import data."""
    side, quantity = _canonical_position(event, quantity)
    return CanonicalTrade(
        lot_id=event.lot_id,
        trade_id="",
        underlying=event.underlying,
        symbol=event.symbol,
        open_date=None,
        exp_date=event.exp_date,
        call_or_put=event.call_or_put,
        side=side,
        strike=event.strike,
        stock_price_open=None,
        premium=None,
        quantity=quantity,
        fees=fees,
        exit_price=_resolve_close_exit_price(event),
        close_date=_resolve_close_date(event),
        account=event.account,
        stock=_resolve_stock(event.underlying),
        status=status,
        close_event_id=canonical_close_event_id(event.lot_id),
    )
