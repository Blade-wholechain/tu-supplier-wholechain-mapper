#!/usr/bin/env python3
"""
Build Wholechain event rows from the Thai Union Big Supplier Sheet.

The script reads the TU supplier workbook, identifies each non-empty species quantity
column, and expands each supplier-sheet row into Wholechain event/product-instance
rows:

    Commission / Catching
    Ship to transhipment vessel
    Receive at transhipment vessel
    Ship to landing port
    Receive at landing port

Usage:
    python build_tu_wholechain_events.py \
        --input "TU Big Supplier Sheet.xlsx" \
        --output "TU Supplier to Wholechain generated.xlsx"

The output is an .xlsx workbook containing a sheet named
"TU Supplier to Wholechain event".
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUTPUT_COLUMNS = [
    "SupplyChainStep",
    "Type",
    "EventTime",
    "EventTimeZone",
    "Id",
    "InvoiceNumber",
    "ProductInstance-LotSerial",
    "ProductInstance-ProductId",
    "ProductInstance-Quantity",
    "PurchaseOrder",
    "Location-Id",
    "ShipFromLocation-Id",
    "ShipToLocation-Id",
]

# Mapping from TU quantity columns to Wholechain product IDs/names.
# Add more species columns here if the supplier sheet gains them later.
SPECIES_QUANTITY_COLUMNS = {
    "QDID_skipjack": "Skipjack",
    "QDID_Yellowfin": "Yellowfin",
    "QDID_Big_eye": "Big Eye",
    "QDID_ALB": "ALB",
}

# Event times follow the notes in the mapping workbook.
# Commission uses 13:00 to match the uploaded mapped example.
# Change to time(12, 0) if you want to follow the note tab literally.
COMMISSION_TIME = time(13, 0)
SHIP_TO_TRANSHIP_TIME = time(14, 0)
RECEIVE_AT_TRANSHIP_TIME = time(15, 0)
SHIP_TO_LANDING_TIME = time(17, 0)
RECEIVE_AT_LANDING_TIME = time(18, 0)

EVENT_TIME_ZONE = "+7:00"
LANDING_PORT_ID = "BANGKOK PORT"


@dataclass(frozen=True)
class ProductLine:
    product_id: str
    quantity: Decimal


@dataclass(frozen=True)
class EventDefinition:
    step: str
    event_type: str
    date_field: str
    event_time: time
    location_field: Optional[str] = None
    ship_from_field: Optional[str] = None
    ship_to_field: Optional[str] = None
    hardcoded_ship_to: Optional[str] = None
    # If set, this event shares an ID with another event whose key is built with
    # the same id_alias. Use this to match receive-at-tranship IDs to the ship event.
    id_alias: Optional[str] = None


EVENT_DEFINITIONS: Sequence[EventDefinition] = [
    EventDefinition(
        step="Catching",
        event_type="Commission",
        date_field="Period_Of_Catch_End_Date",
        event_time=COMMISSION_TIME,
        location_field="Fish_Vessel_Name",
        id_alias="catching",
    ),
    EventDefinition(
        step="Shipping to transhipment",
        event_type="Ship",
        date_field="TRANSHIPMENTPERIOD_Start",
        event_time=SHIP_TO_TRANSHIP_TIME,
        ship_from_field="Fish_Vessel_Name",
        ship_to_field="Carrier_Name",
        id_alias="transhipment_movement",
    ),
    EventDefinition(
        step="Receiving at transhipment",
        event_type="Receive",
        date_field="TRANSHIPMENTPERIOD_End",
        event_time=RECEIVE_AT_TRANSHIP_TIME,
        ship_from_field="Fish_Vessel_Name",
        ship_to_field="Carrier_Name",
        id_alias="transhipment_movement",
    ),
    EventDefinition(
        step="Shipping to landing",
        event_type="Ship",
        date_field="Unload_Start_Date",
        event_time=SHIP_TO_LANDING_TIME,
        ship_from_field="Carrier_Name",
        hardcoded_ship_to=LANDING_PORT_ID,
        id_alias="landing_movement",
    ),
    EventDefinition(
        step="Receiving at landing",
        event_type="Receive",
        date_field="Unload_Finish_Date",
        event_time=RECEIVE_AT_LANDING_TIME,
        ship_from_field="Carrier_Name",
        hardcoded_ship_to=LANDING_PORT_ID,
        id_alias="landing_movement",
    ),
]


class EventIdAllocator:
    """Assigns stable sequential IDs to logical events."""

    def __init__(self) -> None:
        self._next_id = 1
        self._ids: Dict[Tuple[Any, ...], int] = {}

    def get_id(self, key: Tuple[Any, ...]) -> int:
        if key not in self._ids:
            self._ids[key] = self._next_id
            self._next_id += 1
        return self._ids[key]


def normalize_header(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip().replace(" ", "_").replace(".", "_")


def find_header_row(ws, required_headers: Sequence[str]) -> int:
    """Find the row containing the normalized supplier sheet headers."""
    required = set(required_headers)
    for row in range(1, min(ws.max_row, 30) + 1):
        headers = {normalize_header(cell.value) for cell in ws[row]}
        if required.issubset(headers):
            return row
    raise ValueError(
        f"Could not find a header row containing required columns: {sorted(required)}"
    )


def build_header_index(ws, header_row: int) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for idx, cell in enumerate(ws[header_row], start=1):
        name = normalize_header(cell.value)
        if name and name not in headers:
            headers[name] = idx
    return headers


def cell_value(row: Sequence[Any], headers: Dict[str, int], field: str) -> Any:
    idx = headers.get(field)
    if not idx or idx > len(row):
        return None
    value = row[idx - 1]
    # Excel sometimes auto-converts lot numbers like 1/1 or 7/1 into dates.
    # The supplier-sheet business value is the lot code, so reconstruct M/D.
    if field == "Lot_no" and isinstance(value, (datetime, date)):
        return f"{value.month}/{value.day}"
    return value


def first_present(row: Sequence[Any], headers: Dict[str, int], fields: Sequence[str]) -> Any:
    for field in fields:
        value = cell_value(row, headers, field)
        if value not in (None, ""):
            return value
    return None


def to_decimal(value: Any) -> Optional[Decimal]:
    if value in (None, ""):
        return None
    try:
        result = Decimal(str(value).strip())
    except (InvalidOperation, AttributeError):
        return None
    if result == 0:
        return None
    return result



def month_to_number(value: Any) -> Optional[int]:
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    text = str(value).strip().lower()
    month_names = {
        "jan": 1, "january": 1,
        "feb": 2, "february": 2,
        "mar": 3, "march": 3,
        "apr": 4, "april": 4,
        "may": 5,
        "jun": 6, "june": 6,
        "jul": 7, "july": 7,
        "aug": 8, "august": 8,
        "sep": 9, "sept": 9, "september": 9,
        "oct": 10, "october": 10,
        "nov": 11, "november": 11,
        "dec": 12, "december": 12,
    }
    return month_names.get(text)

def to_date(value: Any) -> Optional[date]:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        # openpyxl normally converts Excel dates when the cell is date-formatted,
        # so a bare number is probably not a usable date here.
        return None
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def date_from_parts(row: Sequence[Any], headers: Dict[str, int], prefix: str) -> Optional[date]:
    """Build catch start/end dates from day/month/year columns."""
    day = cell_value(row, headers, f"{prefix}_day")
    month = cell_value(row, headers, f"{prefix}_month") or cell_value(row, headers, f"{prefix}_Month")
    year = cell_value(row, headers, f"{prefix}_year")
    if day in (None, "") or month in (None, "") or year in (None, ""):
        return None
    month_number = month_to_number(month)
    if month_number is None:
        return None
    try:
        return date(int(year), month_number, int(day))
    except (TypeError, ValueError):
        return None


def get_event_date(row: Sequence[Any], headers: Dict[str, int], field: str) -> Optional[date]:
    if field == "Period_Of_Catch_End_Date":
        return date_from_parts(row, headers, "End_catch")
    if field == "Period_Of_Catch_Start_Date":
        return date_from_parts(row, headers, "Start_catch")
    return to_date(cell_value(row, headers, field))


def format_event_time(event_date: date, event_clock: time) -> str:
    # This matches the structure in the user's mapped file. The separate
    # EventTimeZone column carries the +7:00 business timezone.
    return datetime.combine(event_date, event_clock).strftime("%Y-%m-%dT%H:%M:%S+00:00")


def extract_product_lines(row: Sequence[Any], headers: Dict[str, int]) -> List[ProductLine]:
    products: List[ProductLine] = []
    for quantity_field, product_id in SPECIES_QUANTITY_COLUMNS.items():
        quantity = to_decimal(cell_value(row, headers, quantity_field))
        if quantity is not None:
            products.append(ProductLine(product_id=product_id, quantity=quantity))
    return products


def event_key(
    event_def: EventDefinition,
    row: Sequence[Any],
    headers: Dict[str, int],
    source_row_number: int,
) -> Tuple[Any, ...]:
    """Build the logical event key used to allocate/reuse an event ID."""
    alias = event_def.id_alias or event_def.step

    invoice = cell_value(row, headers, "Invoice_no")
    lot = cell_value(row, headers, "Lot_no")
    po = cell_value(row, headers, "PO_Number")
    vessel = cell_value(row, headers, "Fish_Vessel_Name")
    carrier = cell_value(row, headers, "Carrier_Name")

    # Use the movement start date for paired ship/receive IDs. This means the
    # receive-at-tranship event shares the ship-to-tranship ID, and receive-at-
    # landing shares the ship-to-landing ID.
    if alias == "transhipment_movement":
        event_date = get_event_date(row, headers, "TRANSHIPMENTPERIOD_Start")
    elif alias == "landing_movement":
        event_date = get_event_date(row, headers, "Unload_Start_Date")
    else:
        event_date = get_event_date(row, headers, event_def.date_field)

    return (
        alias,
        event_date.isoformat() if event_date else None,
        str(invoice or ""),
        str(po or ""),
        str(lot or ""),
        str(vessel or ""),
        str(carrier or ""),
        source_row_number,
    )


def make_event_rows(
    source_row: Sequence[Any],
    headers: Dict[str, int],
    source_row_number: int,
    id_allocator: EventIdAllocator,
) -> List[List[Any]]:
    product_lines = extract_product_lines(source_row, headers)
    if not product_lines:
        return []

    invoice = cell_value(source_row, headers, "Invoice_no")
    lot = cell_value(source_row, headers, "Lot_no")
    po = cell_value(source_row, headers, "PO_Number")

    event_rows: List[List[Any]] = []
    for event_def in EVENT_DEFINITIONS:
        event_date = get_event_date(source_row, headers, event_def.date_field)
        if event_date is None:
            # Skip incomplete stages rather than invent dates.
            continue

        event_id = id_allocator.get_id(event_key(event_def, source_row, headers, source_row_number))
        event_time = format_event_time(event_date, event_def.event_time)

        location_id = cell_value(source_row, headers, event_def.location_field) if event_def.location_field else None
        ship_from = cell_value(source_row, headers, event_def.ship_from_field) if event_def.ship_from_field else None
        ship_to = (
            event_def.hardcoded_ship_to
            if event_def.hardcoded_ship_to is not None
            else cell_value(source_row, headers, event_def.ship_to_field) if event_def.ship_to_field else None
        )

        for product in product_lines:
            quantity: Any = int(product.quantity) if product.quantity == product.quantity.to_integral_value() else float(product.quantity)
            event_rows.append([
                event_def.step,
                event_def.event_type,
                event_time,
                EVENT_TIME_ZONE,
                event_id,
                invoice,
                lot,
                product.product_id,
                quantity,
                po,
                location_id,
                ship_from,
                ship_to,
            ])

    return event_rows


def make_rows_for_event_definition(
    event_def: EventDefinition,
    source_row: Sequence[Any],
    headers: Dict[str, int],
    source_row_number: int,
    id_allocator: EventIdAllocator,
) -> List[List[Any]]:
    product_lines = extract_product_lines(source_row, headers)
    if not product_lines:
        return []

    event_date = get_event_date(source_row, headers, event_def.date_field)
    if event_date is None:
        return []

    invoice = cell_value(source_row, headers, "Invoice_no")
    lot = cell_value(source_row, headers, "Lot_no")
    po = cell_value(source_row, headers, "PO_Number")

    event_id = id_allocator.get_id(event_key(event_def, source_row, headers, source_row_number))
    event_time = format_event_time(event_date, event_def.event_time)
    location_id = cell_value(source_row, headers, event_def.location_field) if event_def.location_field else None
    ship_from = cell_value(source_row, headers, event_def.ship_from_field) if event_def.ship_from_field else None
    ship_to = (
        event_def.hardcoded_ship_to
        if event_def.hardcoded_ship_to is not None
        else cell_value(source_row, headers, event_def.ship_to_field) if event_def.ship_to_field else None
    )

    rows: List[List[Any]] = []
    for product in product_lines:
        quantity: Any = int(product.quantity) if product.quantity == product.quantity.to_integral_value() else float(product.quantity)
        rows.append([
            event_def.step,
            event_def.event_type,
            event_time,
            EVENT_TIME_ZONE,
            event_id,
            invoice,
            lot,
            product.product_id,
            quantity,
            po,
            location_id,
            ship_from,
            ship_to,
        ])
    return rows


def generate_events(input_path: Path) -> List[List[Any]]:
    wb = load_workbook(input_path, data_only=True, read_only=True)
    ws = wb.active

    header_row = find_header_row(ws, ["Invoice_no", "PO_Number", "Lot_no", "Fish_Vessel_Name"])
    headers = build_header_index(ws, header_row)

    required = ["Invoice_no", "PO_Number", "Lot_no", "Fish_Vessel_Name", "Carrier_Name"]
    missing = [field for field in required if field not in headers]
    if missing:
        raise ValueError(f"Missing required supplier-sheet columns: {missing}")

    source_rows = []
    for excel_row_number, row in enumerate(
        ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1
    ):
        if any(value not in (None, "") for value in row):
            source_rows.append((excel_row_number, row))

    id_allocator = EventIdAllocator()
    output_rows: List[List[Any]] = [OUTPUT_COLUMNS]

    # Stage-major output matches the hand-built mapping: all Commissions first,
    # then all Ship-to-transhipment rows, then all Receive rows, etc.
    for event_def in EVENT_DEFINITIONS:
        for excel_row_number, row in source_rows:
            output_rows.extend(
                make_rows_for_event_definition(event_def, row, headers, excel_row_number, id_allocator)
            )

    return output_rows


def autosize(ws) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[letter]:
            value = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(value))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 36)


def write_output(output_rows: List[List[Any]], output_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "TU Supplier to Wholechain event"

    for row in output_rows:
        ws.append(row)

    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)
    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Wholechain events from TU Big Supplier Sheet.")
    parser.add_argument(
        "--input",
        default="TU_Sheet.xlsx",
        help="Input supplier workbook. Defaults to 'TU Big Supplier Sheet.xlsx'.",
    )
    parser.add_argument(
        "--output",
        default="TU Supplier to Wholechain generated.xlsx",
        help="Output Wholechain workbook. Defaults to 'TU Supplier to Wholechain generated.xlsx'.",
    )
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    rows = generate_events(input_path)
    write_output(rows, output_path)
    print(f"Wrote {len(rows) - 1} Wholechain event/product rows to {output_path}")


if __name__ == "__main__":
    main()
