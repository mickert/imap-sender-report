#!/usr/bin/env python3
# ================================================================
# IMAP Sender Report Script
#
# MIT License (Modified for Educational Use)
# Copyright (c) 2025 Michel Sijmons - michel.sijmons.net
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to use,
# copy, modify, merge, publish, distribute, sublicense, and/or sell copies of
# the Software, subject to the following conditions:
#
# 1. Attribution must be given to the original developer(s).
# 2. This Software is provided strictly for educational use only.
# 3. No claims are made regarding functionality, fitness for purpose, or accuracy.
# 4. The developer(s) shall not be held liable for any damages, losses, or issues
#    arising from the use, misuse, or inability to use this Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND.
# ================================================================

__version__ = "1.0.0"  # initial public release

import imaplib
import email
import csv
import json
import logging
import configparser
import sys
import concurrent.futures
from email.utils import getaddresses, parsedate_to_datetime
from collections import defaultdict
from pathlib import Path
from datetime import datetime, timezone
from openpyxl import Workbook

# ------------------------------------------------------------
# Help
# ------------------------------------------------------------
def print_help():
    print(f"IMAP Sender Report v{__version__}")
    print("""
Usage:
    python imap_sender_report.py <config1.ini> [config2.ini ...]
    python imap_sender_report.py -h | --help
    python imap_sender_report.py -v | --version

Config Sections:
    [IMAP]    - Server, port, user, pass
    [Filter]  - target_domain, date_filter, excluded_sender_domains
    [Folders] - exclude
    [General] - progress_frequency, output_formats, excel_sheet, csv_delimiter, date_format

Output Formats:
    - csv   : Comma-delimited file
    - tab   : Tab-delimited file
    - xlsx  : Excel workbook (requires openpyxl)
    - json  : Structured JSON file (UTF-8, indented)

Excel Export Notes:
    - To enable XLSX export, include 'xlsx' in output_formats.
    - Install the 'openpyxl' module: pip install openpyxl
    - Excel output includes autofilter, frozen header row, and auto-sized columns.
    - Sheet name can be set with 'excel_sheet' in config.

Examples:
    output_formats = csv, tab, xlsx, json
    excel_sheet = Mailflow
    csv_delimiter = ;
    date_format = %d-%m-%Y %H:%M

------------------------------------------------------------
Copyright (c) 2025 Michel Sijmons - michel.sijmons.net
Distributed under MIT License (Modified for Educational Use, see LICENSE file or source)

This Software is provided strictly for educational use only.
No claims are made regarding functionality, fitness for purpose, or accuracy.
The developer(s) shall not be held liable for any damages, losses, or issues
arising from the use, misuse, or inability to use this Software.
------------------------------------------------------------
""")

# ------------------------------------------------------------
# Utility
# ------------------------------------------------------------
def escape_folder_name(name: str) -> str:
    if " " in name or "/" in name or "&" in name:
        return f'"{name}"'
    return name

def ts_print(msg: str):
    now = datetime.now().strftime("[%H:%M:%S]")
    print(f"{now} {msg}")

# ------------------------------------------------------------
# Mailbox Processing
# ------------------------------------------------------------
def process_mailbox(config_file: str):
    start_time = datetime.now()

    if not Path(config_file).exists():
        ts_print(f"[{config_file}] Config file not found.")
        return (config_file, [], 0, "0:00:00")

    config = configparser.ConfigParser(interpolation=None)
    try:
        config.read(config_file)
    except Exception as e:
        ts_print(f"[{config_file}] Failed to read config: {e}")
        return (config_file, [], 0, "0:00:00")

    IMAP_SERVER = config["IMAP"].get("server")
    IMAP_PORT = config["IMAP"].getint("port", 993)
    USERNAME = config["IMAP"].get("user")
    PASSWORD = config["IMAP"].get("pass")

    TARGET_DOMAIN = config["Filter"].get("target_domain", "").strip()
    DATE_FILTER = config["Filter"].get("date_filter", "").strip()
    EXCLUDED_SENDER_DOMAINS = {d.strip().lower() for d in config["Filter"].get("excluded_sender_domains", "").split(",") if d.strip()}

    exclude_raw = config["Folders"].get("exclude", "")
    EXCLUDE_FOLDERS = {f.strip().lower() for f in exclude_raw.split(",") if f.strip()}

    PROGRESS_FREQ = config["General"].getint("progress_frequency", 500)

    # --- Per-mailbox logger ---
    server_tld = IMAP_SERVER.replace(".", "_")
    log_filename = f"imap_sender_report_{server_tld}_{USERNAME}.log"

    logger = logging.getLogger(f"{server_tld}_{USERNAME}")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        fh = logging.FileHandler(log_filename, mode="w", encoding="utf-8")
        formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
        fh.setFormatter(formatter)
        logger.addHandler(fh)

    logger.info(f"Started processing {config_file}, logging to {log_filename}")
    ts_print(f"[{config_file}] Logging to {log_filename}")

    # --- Connect ---
    try:
        mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT)
        mail.login(USERNAME, PASSWORD)
        logger.info(f"Connected to {IMAP_SERVER} as {USERNAME}")
        ts_print(f"[{config_file}] Connected to {IMAP_SERVER} as {USERNAME}")
    except Exception as e:
        logger.error(f"Failed to connect/login: {e}")
        ts_print(f"[{config_file}] Failed to connect/login: {e}")
        return (config_file, [], 0, "0:00:00")


    # --- Collect senders/recipients with last occurrence ---
    from_to_map = defaultdict(lambda: {"tos": set(), "last_date": None})

    status, folders = mail.list()
    if status != "OK":
        logger.error("Failed to list folders.")
        folders = []

    total_folders = len(folders)
    processed_folders = 0
    total_messages = 0

    for folder in folders:
        try:
            parts = folder.decode().split(' "/" ')
            if len(parts) == 2:
                folder_name = parts[1].strip('"')
            else:
                continue

            if folder_name.lower() in EXCLUDE_FOLDERS:
                logger.info(f"Skipping excluded folder: {folder_name}")
                continue

            processed_folders += 1
            ts_print(f"[{config_file}] Processing folder {processed_folders}/{total_folders}: {folder_name}")
            logger.info(f"Processing folder {processed_folders}/{total_folders}: {folder_name}")

            escaped_name = escape_folder_name(folder_name)
            status, _ = mail.select(escaped_name)
            if status != "OK":
                logger.warning(f"Could not select folder: {folder_name}")
                continue

            search_parts = []
            if TARGET_DOMAIN:
                search_parts.append(f'TO "{TARGET_DOMAIN}"')
            if DATE_FILTER:
                search_parts.append(DATE_FILTER)

            search_query = " ".join(search_parts) if search_parts else "ALL"

            status, data = mail.search(None, search_query)
            if status != "OK":
                logger.warning(f"Search failed in folder: {folder_name}")
                continue

            message_ids = data[0].split()
            if not message_ids:
                continue

            folder_message_count = len(message_ids)
            total_messages += folder_message_count
            ts_print(f"[{config_file}] Found {folder_message_count} messages in {folder_name}")
            logger.info(f"Found {folder_message_count} messages in {folder_name}")

            for i in range(0, folder_message_count, 100):
                batch_ids = b",".join(message_ids[i:i+100])
                status, msg_data = mail.fetch(batch_ids, "(RFC822.HEADER)")
                if status != "OK":
                    logger.warning(f"Batch fetch failed in {folder_name}")
                    continue

                if i % PROGRESS_FREQ == 0 and i > 0:
                    ts_print(f"[{config_file}] Processed ~{i} messages in {folder_name}")
                    logger.info(f"Processed ~{i} messages in {folder_name}")

                for response in msg_data:
                    if not isinstance(response, tuple):
                        continue
                    raw_email = response[1]
                    msg = email.message_from_bytes(raw_email)

                    from_addrs = getaddresses(msg.get_all("From", []))
                    recipient_addrs = (
                        getaddresses(msg.get_all("To", [])) +
                        getaddresses(msg.get_all("Cc", [])) +
                        getaddresses(msg.get_all("Bcc", []))
                    )

                    msg_date = msg.get("Date")
                    parsed_date = None
                    if msg_date:
                        try:
                            dt = parsedate_to_datetime(msg_date)
                            if dt.tzinfo is not None:
                                dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
                            parsed_date = dt
                        except Exception:
                            parsed_date = None

                    for _, to_addr in recipient_addrs:
                        if not TARGET_DOMAIN or to_addr.lower().endswith(TARGET_DOMAIN):
                            for _, from_addr in from_addrs:
                                from_addr = from_addr.lower()
                                if any(from_addr.endswith(dom) for dom in EXCLUDED_SENDER_DOMAINS):
                                    continue

                                to_addr = to_addr.lower()
                                entry = from_to_map[from_addr]
                                entry["tos"].add(to_addr)

                                if parsed_date:
                                    if entry["last_date"] is None or parsed_date > entry["last_date"]:
                                        entry["last_date"] = parsed_date
        except Exception as e:
            logger.error(f"Error processing folder {folder}: {e}")

    mail.logout()

    ts_print(f"[{config_file}] Finished processing {processed_folders} folders, {total_messages} messages total.")
    logger.info(f"Finished processing {processed_folders} folders, {total_messages} messages total.")


    # --- Dynamic output filenames ---
    output_filename_csv = f"output_{server_tld}_{USERNAME}.csv"
    output_filename_tab = f"output_{server_tld}_{USERNAME}.tab.csv"
    output_filename_xlsx = f"output_{server_tld}_{USERNAME}.xlsx"
    output_filename_json = f"output_{server_tld}_{USERNAME}.json"

    # --- Sort and export ---
    sorted_items = sorted(from_to_map.items(), key=lambda kv: kv[0].split("@")[-1])

    try:
        # Parse formats from config, default to csv+tab
        formats = {f.strip().lower() for f in config["General"].get("output_formats", "csv, tab").split(",")}
        sheet_name = config["General"].get("excel_sheet", "Mailflow")
        csv_delimiter = config["General"].get("csv_delimiter", ",")
        date_format = config["General"].get("date_format", "%Y-%m-%d %H:%M:%S")

        # Try Excel support if requested
        excel_enabled = False
        if "xlsx" in formats:
            try:
                from openpyxl import Workbook
                from openpyxl.utils import get_column_letter
                from openpyxl.styles import PatternFill
                excel_enabled = True
                wb = Workbook()
                ws = wb.active
                ws.title = sheet_name
                ws.append(["From", "To (unique, aggregated)", "Last Occurrence"])
                col_widths = [len("From"), len("To (unique, aggregated)"), len("Last Occurrence")]
                # Style header
                for cell in ws[1]:
                    cell.fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            except ImportError:
                ts_print(f"[{config_file}] openpyxl not installed, skipping XLSX export")
                formats.discard("xlsx")

        # Open CSV/tab files if requested
        f_csv = open(output_filename_csv, "w", newline="", encoding="utf-8") if "csv" in formats else None
        f_tab = open(output_filename_tab, "w", newline="", encoding="utf-8") if "tab" in formats else None

        writer_csv = csv.writer(f_csv, delimiter=csv_delimiter) if f_csv else None
        writer_tab = csv.writer(f_tab, delimiter="\t") if f_tab else None

        header = ["From", "To (unique, aggregated)", "Last Occurrence"]
        if writer_csv: writer_csv.writerow(header)
        if writer_tab: writer_tab.writerow(header)

        # Prepare JSON rows if requested
        json_rows = [] if "json" in formats else None

        row_count = 0

        # Single loop through items
        for from_addr, data in sorted_items:
            to_list = "; ".join(sorted(data["tos"])) if data["tos"] else "(none)"
            last_date_str = data["last_date"].strftime(date_format) if data["last_date"] else ""
            row = [from_addr, to_list, last_date_str]

            # Write CSV/TAB
            if writer_csv: writer_csv.writerow(row)
            if writer_tab: writer_tab.writerow(row)

            # Write XLSX
            if excel_enabled:
                ws.append(row)
                for i, value in enumerate(row):
                    if value is None:
                        continue
                    col_widths[i] = max(col_widths[i], len(str(value)))

            # Collect JSON
            if json_rows is not None:
                json_rows.append({
                    "from": from_addr,
                    "to": sorted(data["tos"]) if data["tos"] else [],
                    "last_occurrence": last_date_str
                })

            row_count += 1

        # Close files
        if f_csv:
            f_csv.close()
            logger.info(f"CSV file '{output_filename_csv}' created successfully.")
            ts_print(f"[{config_file}] CSV file '{output_filename_csv}' created successfully.")
        if f_tab:
            f_tab.close()
            logger.info(f"TAB-CSV file '{output_filename_tab}' created successfully.")
            ts_print(f"[{config_file}] TAB-CSV file '{output_filename_tab}' created successfully.")

        # Save Excel file with autofilter, frozen header, and auto-sizing
        if excel_enabled:
            ws.auto_filter.ref = ws.dimensions
            ws.freeze_panes = "A2"
            for i, width in enumerate(col_widths, 1):
                ws.column_dimensions[get_column_letter(i)].width = width + 2
            wb.save(output_filename_xlsx)
            logger.info(f"XLSX file '{output_filename_xlsx}' created successfully.")
            ts_print(f"[{config_file}] XLSX file '{output_filename_xlsx}' created successfully.")

        # Write JSON file
        if json_rows is not None:
            try:
                import json
                with open(output_filename_json, "w", encoding="utf-8") as jf:
                    json.dump(json_rows, jf, indent=2, ensure_ascii=False)
                logger.info(f"JSON file '{output_filename_json}' created successfully.")
                ts_print(f"[{config_file}] JSON file '{output_filename_json}' created successfully.")
            except Exception as e:
                logger.error(f"Failed to write JSON file: {e}")
                ts_print(f"[{config_file}] Failed to write JSON file: {e}")

        # Per-mailbox console summary
        written_formats = []
        if f_csv: written_formats.append("CSV")
        if f_tab: written_formats.append("TAB")
        if excel_enabled: written_formats.append("XLSX")
        if json_rows is not None: written_formats.append("JSON")

        if row_count == 0 or not written_formats:
            ts_print(f"[{config_file}] ⚠️ No output generated (rows={row_count}, formats={', '.join(written_formats) or 'NONE'})")
        else:
            ts_print(f"[{config_file}] Exported {row_count} rows in formats: {', '.join(written_formats)}")

        # Return summary info for global report (include duration)
        end_time = datetime.now()
        duration = end_time - start_time
        return (config_file, written_formats, row_count, str(duration).split('.')[0])

    except Exception as e:
        logger.error(f"Failed to write output files: {e}")
        ts_print(f"[{config_file}] Failed to write output files: {e}")
        # Return failure summary
        end_time = datetime.now()
        duration = end_time - start_time
        return (config_file, [], 0, str(duration).split('.')[0])


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python imap_sender_report.py <config1.ini> [config2.ini ...]")
        print("# MIT License (Modified for Educational Use, see LICENSE)")
        print("# Copyright (c) 2025 Michel Sijmons - michel.sijmons.net")
        print('# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND.')
        sys.exit(1)

    if any(arg.lower() in ("-v", "--version") for arg in sys.argv[1:]):
        print(f"IMAP Sender Report v{__version__}")
        print("Copyright (c) 2025 Michel Sijmons - michel.sijmons.net")
        print("Distributed under MIT License (Modified for Educational Use)")
        sys.exit(0)

    if any(arg.lower() in ("-h", "--help", "-?") for arg in sys.argv[1:]):
        print_help()
        sys.exit(0)

    config_files = sys.argv[1:]
    results = []

    start_time = datetime.now()
    with concurrent.futures.ThreadPoolExecutor() as executor:
        futures = {executor.submit(process_mailbox, cfg): cfg for cfg in config_files}
        for future in concurrent.futures.as_completed(futures):
            cfg = futures[future]
            try:
                result = future.result()
                if result:
                    results.append(result)
                ts_print(f"[{cfg}] Completed successfully")
            except Exception as e:
                ts_print(f"[{cfg}] Error: {e}")
                results.append((cfg, [], 0, "0:00:00"))

    # --- Global summary ---
    finished_at = datetime.now()
    total_duration = finished_at - start_time

    summary_lines = []
    summary_lines.append("=== Export Summary (finished at {}, total duration {}) ===".format(
        finished_at.strftime("%Y-%m-%d %H:%M:%S"), str(total_duration).split('.')[0]))
    summary_lines.append("{:<20} | {:<20} | {:<5} | {:<8}".format("Mailbox (config)", "Formats", "Rows", "Duration"))
    summary_lines.append("-" * 65)
    for cfg, formats, rows, duration in results:
        if rows == 0 or not formats:
            summary_lines.append("{:<20} | {:<20} | {:<5} | {:<8} ⚠️".format(cfg, ", ".join(formats), rows, duration))
        else:
            summary_lines.append("{:<20} | {:<20} | {:<5} | {:<8}".format(cfg, ", ".join(formats), rows, duration))

    # Print to console
    print("\n".join(summary_lines))

    # Also log to generic log file
    logging.basicConfig(
        filename="imap_sender_report.log",
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s"
    )
    for line in summary_lines:
        logging.info(line)
