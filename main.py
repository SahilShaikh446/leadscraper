"""SmartEdge Business Solutions - Google Maps Lead Scraper Bot.

Reads pending City + Category rows from smartedge_leads.xlsx ('Search_Queue' tab),
searches Google Maps via Selenium (Windows 7 / Chrome 109 / Supermium compatible),
and writes extracted business leads into the 'Leads' tab for sales pitching.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict

from excel_manager import ExcelLeadManager
from gmaps_scraper import (
    CaptchaOrBlockError,
    ScraperConfig,
    create_driver,
    scrape_city_category,
)

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = BASE_DIR / "config.json"
PROFILE_DIR = BASE_DIR / "gmaps_chrome_profile"


def load_config(config_path: Path) -> Dict[str, Any]:
    defaults: Dict[str, Any] = {
        "excel_file": "smartedge_leads.xlsx",
        "backup_csv_file": "leads_backup.csv",
        "default_max_results": 25,
        "min_delay_seconds": 1.8,
        "max_delay_seconds": 3.5,
        "scroll_pause_seconds": 2.0,
        "page_load_timeout_seconds": 30,
        "headless": False,
        "skip_duplicates": True,
        "custom_chrome_path": "",
        "custom_chromedriver_path": "",
    }
    if config_path.exists():
        with open(config_path, "r", encoding="utf-8") as f:
            user_cfg = json.load(f)
        if isinstance(user_cfg, dict):
            defaults.update(user_cfg)
    return defaults


def resolve_path(raw_path: str) -> Path:
    path = Path(raw_path)
    return path if path.is_absolute() else (BASE_DIR / path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="SmartEdge Google Maps Lead Scraper (Windows 7 / VS Code ready)"
    )
    parser.add_argument(
        "--config",
        default=str(DEFAULT_CONFIG_PATH),
        help="Path to config.json",
    )
    parser.add_argument(
        "--excel",
        default=None,
        help="Override Excel workbook path from config.json",
    )
    parser.add_argument(
        "--max-results",
        type=int,
        default=None,
        help="Override default max results per City/Category row",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate config and Excel Search_Queue without launching Chrome",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    cfg = load_config(Path(args.config))

    excel_path = resolve_path(args.excel or str(cfg["excel_file"]))
    backup_csv_path = (
        resolve_path(str(cfg["backup_csv_file"])) if cfg.get("backup_csv_file") else None
    )
    default_max = args.max_results or int(cfg["default_max_results"])
    skip_duplicates = bool(cfg.get("skip_duplicates", True))

    print("=" * 68)
    print("  SMARTEDGE BUSINESS SOLUTIONS - GOOGLE MAPS LEAD SCRAPER")
    print("=" * 68)
    print(f"[INFO] Workbook : {excel_path}")
    print(f"[INFO] Backup   : {backup_csv_path}")

    existed_before = excel_path.exists()
    manager = ExcelLeadManager(excel_path=excel_path, backup_csv_path=backup_csv_path)
    if not existed_before:
        print(f"[INFO] Created sample workbook: {excel_path}")

    pending = manager.get_pending_searches(default_max_results=default_max)
    print(f"[INFO] Pending searches in '{excel_path.name}': {len(pending)}")
    for idx, task in enumerate(pending, start=1):
        print(
            f"  {idx}. City='{task['city']}' | Category='{task['category']}' "
            f"| Max={task['max_results']} (Row {task['row_idx']})"
        )

    if args.dry_run:
        print("\n[OK] Dry run complete. No browser launched.")
        return 0

    if not pending:
        print(
            "\n[INFO] No 'Pending' rows found in Search_Queue. "
            "Add rows with Queue Status = 'Pending' and run again."
        )
        return 0

    scraper_cfg = ScraperConfig(
        default_max_results=default_max,
        min_delay_seconds=float(cfg["min_delay_seconds"]),
        max_delay_seconds=float(cfg["max_delay_seconds"]),
        scroll_pause_seconds=float(cfg["scroll_pause_seconds"]),
        page_load_timeout_seconds=int(cfg["page_load_timeout_seconds"]),
        headless=bool(args.headless or cfg.get("headless", False)),
        custom_chrome_path=str(cfg.get("custom_chrome_path", "")),
        custom_chromedriver_path=str(cfg.get("custom_chromedriver_path", "")),
    )

    driver = None
    total_added = 0

    try:
        driver = create_driver(PROFILE_DIR, scraper_cfg)

        for task in pending:
            row_idx = int(task["row_idx"])
            city = str(task["city"])
            category = str(task["category"])
            max_results = int(task["max_results"])

            added_for_row = 0

            def _save_lead_immediately(lead: Dict[str, object]) -> None:
                nonlocal added_for_row, total_added
                if manager.add_lead(lead, skip_duplicates=skip_duplicates):
                    added_for_row += 1
                    total_added += 1
                else:
                    print(f"    [DUP] Skipped duplicate: {lead.get('Business Name', '')}")
                # Save periodically during large scrapes
                if added_for_row > 0 and added_for_row % 5 == 0:
                    manager.save_workbook()

            try:
                scraped = scrape_city_category(
                    driver=driver,
                    city=city,
                    category=category,
                    max_results=max_results,
                    config=scraper_cfg,
                    on_lead=_save_lead_immediately,
                )
                manager.update_queue_row(
                    row_idx=row_idx,
                    status="Done",
                    results_found=len(scraped),
                )
                manager.save_workbook()
                print(
                    f"[OK] Completed '{category}' in '{city}': "
                    f"{len(scraped)} scraped, {added_for_row} new lead(s) added."
                )
            except CaptchaOrBlockError as exc:
                print(f"\n[BLOCKED] {exc}")
                manager.update_queue_row(
                    row_idx=row_idx,
                    status="Paused (CAPTCHA)",
                    results_found=added_for_row,
                )
                manager.save_workbook()
                print("[INFO] Saved all leads collected so far. Stopping cleanly.")
                return 2
            except Exception as exc:
                print(f"[ERROR] Failed on '{category}' in '{city}': {exc}")
                manager.update_queue_row(
                    row_idx=row_idx,
                    status=f"Error: {str(exc)[:80]}",
                    results_found=added_for_row,
                )
                manager.save_workbook()

        print("\n" + "=" * 68)
        print(f"[DONE] Finished queue. Total new leads added: {total_added}")
        print(f"[DONE] Open '{excel_path.name}' -> 'Leads' tab to review & pitch.")
        print("=" * 68)
        return 0

    except KeyboardInterrupt:
        print("\n[INFO] Interrupted by user. Saving workbook...")
        manager.save_workbook()
        return 130
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass


if __name__ == "__main__":
    sys.exit(main())
