"""Excel workbook management for SmartEdge Google Maps Lead Bot.

Handles creating the sample workbook, reading pending City/Category search rows,
deduplicating existing leads, writing scraped business rows, and backing up to CSV.
Compatible with Python 3.8+ and MS Excel 2007+ (.xlsx).
"""

from __future__ import annotations

import csv
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

QUEUE_SHEET = "Search_Queue"
LEADS_SHEET = "Leads"

QUEUE_HEADERS = [
    "City",
    "Category",
    "Max Results",
    "Queue Status",
    "Results Found",
    "Last Run",
]

LEADS_HEADERS = [
    "City",
    "Category",
    "Business Name",
    "Phone Number",
    "Address",
    "Review Count",
    "Website",
    "Running Ads",
    "Google Maps URL",
    "Profile Active",
    "Status",
]

SAMPLE_QUEUE_ROWS = [
    ["Mumbai", "Digital Marketing Agency", 15, "Pending", "", ""],
    ["Pune", "Dental Clinic", 15, "Pending", "", ""],
    ["Ahmedabad", "Packaging Manufacturer", 15, "Pending", "", ""],
]

HEADER_FILL = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
QUEUE_HEADER_FILL = PatternFill(start_color="0F5132", end_color="0F5132", fill_type="solid")


def _style_header_row(ws: Worksheet, headers: List[str], fill: PatternFill) -> None:
    """Apply consistent formatting, freeze panes, and autofilter to a sheet header."""
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = HEADER_FONT
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"


def _set_column_widths(ws: Worksheet, widths: Dict[int, int]) -> None:
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def create_sample_workbook(excel_path: Path) -> None:
    """Create a fresh SmartEdge leads workbook with Search_Queue and Leads tabs."""
    wb = openpyxl.Workbook()

    ws_queue = wb.active
    ws_queue.title = QUEUE_SHEET
    _style_header_row(ws_queue, QUEUE_HEADERS, QUEUE_HEADER_FILL)
    for row_data in SAMPLE_QUEUE_ROWS:
        ws_queue.append(row_data)
    _set_column_widths(
        ws_queue,
        {1: 20, 2: 30, 3: 14, 4: 16, 5: 15, 6: 22},
    )

    ws_leads = wb.create_sheet(title=LEADS_SHEET)
    _style_header_row(ws_leads, LEADS_HEADERS, HEADER_FILL)
    _set_column_widths(
        ws_leads,
        {
            1: 16,  # City
            2: 24,  # Category
            3: 32,  # Business Name
            4: 18,  # Phone Number
            5: 42,  # Address
            6: 14,  # Review Count
            7: 30,  # Website
            8: 14,  # Running Ads
            9: 46,  # Google Maps URL
            10: 18,  # Profile Active
            11: 14,  # Status
        },
    )

    wb.save(excel_path)


def _ensure_headers(ws: Worksheet, expected_headers: List[str], fill: PatternFill) -> Dict[str, int]:
    """Ensure sheet has expected headers in row 1; returns {header_lower: col_index}."""
    if ws.max_row < 1 or all(ws.cell(row=1, column=c).value is None for c in range(1, len(expected_headers) + 1)):
        _style_header_row(ws, expected_headers, fill)

    header_map: Dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        if val is not None:
            header_map[str(val).strip().lower()] = col_idx

    # Append any missing expected columns at the end
    for header in expected_headers:
        key = header.lower()
        if key not in header_map:
            new_col = ws.max_column + 1 if header_map else 1
            cell = ws.cell(row=1, column=new_col, value=header)
            cell.font = HEADER_FONT
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            header_map[key] = new_col

    return header_map


def _normalize_url(url: str) -> str:
    """Normalize a Google Maps URL for reliable deduplication."""
    if not url:
        return ""
    # Strip query string parameters that vary across sessions
    base = url.split("?")[0].strip().rstrip("/")
    return base.lower()


def _normalize_text(val: str) -> str:
    return re.sub(r"\s+", " ", (val or "").strip().lower())


def _lead_dedup_keys(business_name: str, phone: str, address: str, maps_url: str) -> List[str]:
    keys: List[str] = []
    norm_url = _normalize_url(maps_url)
    if norm_url:
        keys.append(f"url:{norm_url}")
    norm_name = _normalize_text(business_name)
    norm_phone = re.sub(r"\D", "", phone or "")
    norm_addr = _normalize_text(address)
    if norm_name and norm_phone:
        keys.append(f"np:{norm_name}|{norm_phone}")
    elif norm_name and norm_addr:
        keys.append(f"na:{norm_name}|{norm_addr}")
    return keys


class ExcelLeadManager:
    """Manages reading search tasks and saving scraped Google Maps leads."""

    def __init__(self, excel_path: Path, backup_csv_path: Optional[Path] = None) -> None:
        self.excel_path = excel_path
        self.backup_csv_path = backup_csv_path
        if not self.excel_path.exists():
            create_sample_workbook(self.excel_path)

        self.wb = openpyxl.load_workbook(self.excel_path)
        if QUEUE_SHEET not in self.wb.sheetnames:
            # Support single-sheet Excel where first sheet has City/Category columns
            if len(self.wb.sheetnames) >= 1 and self.wb.active is not None:
                ws_first = self.wb.active
                first_row = [str(c.value or "").strip().lower() for c in ws_first[1]]
                if "city" in first_row or "category" in first_row or "keyword" in first_row:
                    ws_first.title = QUEUE_SHEET
                else:
                    ws_q = self.wb.create_sheet(title=QUEUE_SHEET, index=0)
                    _style_header_row(ws_q, QUEUE_HEADERS, QUEUE_HEADER_FILL)
            else:
                ws_q = self.wb.create_sheet(title=QUEUE_SHEET, index=0)
                _style_header_row(ws_q, QUEUE_HEADERS, QUEUE_HEADER_FILL)

        if LEADS_SHEET not in self.wb.sheetnames:
            ws_l = self.wb.create_sheet(title=LEADS_SHEET)
            _style_header_row(ws_l, LEADS_HEADERS, HEADER_FILL)

        self.ws_queue = self.wb[QUEUE_SHEET]
        self.ws_leads = self.wb[LEADS_SHEET]
        self.queue_cols = _ensure_headers(self.ws_queue, QUEUE_HEADERS, QUEUE_HEADER_FILL)
        self.lead_cols = _ensure_headers(self.ws_leads, LEADS_HEADERS, HEADER_FILL)
        self.seen_keys: Set[str] = self._load_existing_lead_keys()
        self.save_workbook()

    def _load_existing_lead_keys(self) -> Set[str]:
        keys: Set[str] = set()
        name_col = self.lead_cols.get("business name", 3)
        phone_col = self.lead_cols.get("phone number", 4)
        addr_col = self.lead_cols.get("address", 5)
        url_col = self.lead_cols.get("google maps url", 9)

        for row_idx in range(2, self.ws_leads.max_row + 1):
            name = str(self.ws_leads.cell(row=row_idx, column=name_col).value or "")
            phone = str(self.ws_leads.cell(row=row_idx, column=phone_col).value or "")
            addr = str(self.ws_leads.cell(row=row_idx, column=addr_col).value or "")
            url = str(self.ws_leads.cell(row=row_idx, column=url_col).value or "")
            for k in _lead_dedup_keys(name, phone, addr, url):
                keys.add(k)
        return keys

    def get_pending_searches(self, default_max_results: int = 25) -> List[Dict[str, object]]:
        """Return rows from Search_Queue whose Queue Status is blank or Pending."""
        city_col = self.queue_cols["city"]
        # Accept either 'Category' or 'Keyword'/'Keywords' column if user renamed it
        cat_col = (
            self.queue_cols.get("category")
            or self.queue_cols.get("keyword")
            or self.queue_cols.get("keywords")
        )
        max_col = self.queue_cols.get("max results")
        status_col = self.queue_cols.get("queue status") or self.queue_cols.get("status")

        tasks: List[Dict[str, object]] = []
        for row_idx in range(2, self.ws_queue.max_row + 1):
            city = str(self.ws_queue.cell(row=row_idx, column=city_col).value or "").strip()
            category = str(self.ws_queue.cell(row=row_idx, column=cat_col).value or "").strip() if cat_col else ""
            if not city and not category:
                continue

            raw_status = (
                str(self.ws_queue.cell(row=row_idx, column=status_col).value or "").strip().lower()
                if status_col
                else ""
            )
            if raw_status not in ("", "pending", "retry"):
                continue

            raw_max = self.ws_queue.cell(row=row_idx, column=max_col).value if max_col else None
            try:
                max_results = int(raw_max) if raw_max not in (None, "") else int(default_max_results)
            except (TypeError, ValueError):
                max_results = int(default_max_results)

            tasks.append(
                {
                    "row_idx": row_idx,
                    "city": city,
                    "category": category,
                    "max_results": max(1, max_results),
                }
            )
        return tasks

    def is_duplicate(self, lead: Dict[str, object]) -> bool:
        keys = _lead_dedup_keys(
            str(lead.get("Business Name", "")),
            str(lead.get("Phone Number", "")),
            str(lead.get("Address", "")),
            str(lead.get("Google Maps URL", "")),
        )
        return any(k in self.seen_keys for k in keys)

    def add_lead(self, lead: Dict[str, object], skip_duplicates: bool = True) -> bool:
        """Append a lead to the Leads tab (and backup CSV). Returns True if added."""
        if skip_duplicates and self.is_duplicate(lead):
            return False

        next_row = self.ws_leads.max_row + 1
        for header in LEADS_HEADERS:
            col_idx = self.lead_cols[header.lower()]
            value = lead.get(header, "")
            cell = self.ws_leads.cell(row=next_row, column=col_idx, value=value)
            if header == "Phone Number" and value:
                cell.number_format = "@"
            elif header == "Review Count" and isinstance(value, int):
                cell.number_format = "#,##0"

        for k in _lead_dedup_keys(
            str(lead.get("Business Name", "")),
            str(lead.get("Phone Number", "")),
            str(lead.get("Address", "")),
            str(lead.get("Google Maps URL", "")),
        ):
            self.seen_keys.add(k)

        self._append_backup_csv(lead)
        return True

    def update_queue_row(self, row_idx: int, status: str, results_found: int) -> None:
        status_col = self.queue_cols.get("queue status") or self.queue_cols.get("status")
        count_col = self.queue_cols.get("results found")
        run_col = self.queue_cols.get("last run")

        if status_col:
            self.ws_queue.cell(row=row_idx, column=status_col, value=status)
        if count_col:
            self.ws_queue.cell(row=row_idx, column=count_col, value=results_found)
        if run_col:
            self.ws_queue.cell(
                row=row_idx,
                column=run_col,
                value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            )

    def save_workbook(self, max_retries: int = 3) -> None:
        """Save Excel workbook, waiting briefly if Excel temporarily holds a file lock."""
        for attempt in range(1, max_retries + 1):
            try:
                self.wb.save(self.excel_path)
                return
            except PermissionError:
                if attempt == max_retries:
                    print(
                        f"\n[WARN] Could not save '{self.excel_path.name}' because it is open in Excel."
                        f" Data is safely backed up in '{self.backup_csv_path}'."
                    )
                    raise
                print(f"[WAIT] '{self.excel_path.name}' is locked (open in Excel?). Retrying in 3s...")
                time.sleep(3)

    def _append_backup_csv(self, lead: Dict[str, object]) -> None:
        if not self.backup_csv_path:
            return
        file_exists = self.backup_csv_path.exists() and self.backup_csv_path.stat().st_size > 0
        with open(self.backup_csv_path, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=LEADS_HEADERS)
            if not file_exists:
                writer.writeheader()
            writer.writerow({h: lead.get(h, "") for h in LEADS_HEADERS})
