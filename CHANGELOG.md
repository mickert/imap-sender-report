# Changelog

---

## [1.0.0] - 2025-11-27
### Added
- Initial public release of **IMAP Sender Report**.
- Support for multiple mailbox configs (`.ini` files).
- Export formats: CSV, TAB, XLSX.
- Excel export with autofilter, frozen header row, auto-sized columns, styled header.
- Per-mailbox logging and global summary table.
- Config options for:
  - `progress_frequency`
  - `output_formats`
  - `excel_sheet`
  - `csv_delimiter`
  - `date_format`
- License banner, help text disclaimer, and `--version` flag.
- **JSON export option**:
  - Structured list of objects with `from`, `to`, and `last_occurrence` fields.
  - UTF‑8 encoding, indented for readability.
  - Enabled by adding `json` to `output_formats` in config.

---
## [Unreleased]
### Planned
- SMTP summary reporting.
- Configurable logging levels.
- Dockerfile for containerized runs.