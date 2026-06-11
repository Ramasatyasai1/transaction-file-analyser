"""
Audit Data Extraction Toolkit
================================
A reusable Python + SQL toolkit for extracting client audit data
from Oracle / MySQL databases using parameterised query templates.

Supports:
  - Date range extraction
  - Transaction ID lookups
  - Status-based filtering
  - Multi-table joins for audit reports
  - CSV / Excel export

Usage:
    python extractor.py --template date_range --start 2024-01-01 --end 2024-01-31
    python extractor.py --template txn_id --ids TXN001,TXN002,TXN003
    python extractor.py --template status_filter --status FAILED
    python extractor.py --list-templates

Author : Thota Rama Satya Sai
GitHub : github.com/Ramasatyasai1
"""

import csv
import argparse
import logging
import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# ── Optional DB drivers (graceful import) ────────────────────────────────────
try:
    import mysql.connector
    MYSQL_AVAILABLE = True
except ImportError:
    MYSQL_AVAILABLE = False

try:
    import cx_Oracle
    ORACLE_AVAILABLE = True
except ImportError:
    ORACLE_AVAILABLE = False

try:
    import openpyxl
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False

from db_config import DB_TYPE, DB_CONFIG

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  [%(levelname)s]  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
logger = logging.getLogger(__name__)


# ── Query Templates ───────────────────────────────────────────────────────────
# All parameterised — no hardcoded values in SQL.
# Add new templates here as needed for your audit use cases.

QUERY_TEMPLATES: Dict[str, Dict[str, Any]] = {

    "date_range": {
        "description": "Extract all transactions within a date range",
        "params":      ["start_date", "end_date"],
        "mysql":  """
            SELECT
                txn_id,
                txn_date,
                file_name,
                source_system,
                target_system,
                status,
                error_code,
                error_message,
                created_by,
                last_updated
            FROM transactions
            WHERE txn_date BETWEEN %s AND %s
            ORDER BY txn_date DESC
        """,
        "oracle": """
            SELECT
                txn_id,
                txn_date,
                file_name,
                source_system,
                target_system,
                status,
                error_code,
                error_message,
                created_by,
                last_updated
            FROM transactions
            WHERE txn_date BETWEEN :start_date AND :end_date
            ORDER BY txn_date DESC
        """
    },

    "txn_id": {
        "description": "Extract specific transactions by ID list",
        "params":      ["txn_ids"],
        "note":        "Pass comma-separated IDs via --ids",
        "mysql":  """
            SELECT
                t.txn_id,
                t.txn_date,
                t.file_name,
                t.source_system,
                t.target_system,
                t.status,
                t.error_code,
                t.error_message,
                a.audit_flag,
                a.reviewed_by
            FROM transactions t
            LEFT JOIN audit_log a ON t.txn_id = a.txn_id
            WHERE t.txn_id IN ({placeholders})
            ORDER BY t.txn_date DESC
        """,
        "oracle": """
            SELECT
                t.txn_id,
                t.txn_date,
                t.file_name,
                t.source_system,
                t.target_system,
                t.status,
                t.error_code,
                t.error_message,
                a.audit_flag,
                a.reviewed_by
            FROM transactions t
            LEFT JOIN audit_log a ON t.txn_id = a.txn_id
            WHERE t.txn_id IN ({placeholders})
            ORDER BY t.txn_date DESC
        """
    },

    "status_filter": {
        "description": "Extract transactions by status (e.g. FAILED, SUCCESS, PENDING)",
        "params":      ["status"],
        "mysql":  """
            SELECT
                txn_id,
                txn_date,
                file_name,
                status,
                error_code,
                error_message,
                retry_count,
                last_updated
            FROM transactions
            WHERE status = %s
            ORDER BY txn_date DESC
            LIMIT 5000
        """,
        "oracle": """
            SELECT
                txn_id,
                txn_date,
                file_name,
                status,
                error_code,
                error_message,
                retry_count,
                last_updated
            FROM transactions
            WHERE status = :status
            AND ROWNUM <= 5000
            ORDER BY txn_date DESC
        """
    },

    "failed_summary": {
        "description": "Aggregate count of failures grouped by error code and source system",
        "params":      ["start_date", "end_date"],
        "mysql":  """
            SELECT
                error_code,
                source_system,
                COUNT(*)          AS failure_count,
                MIN(txn_date)     AS first_occurrence,
                MAX(txn_date)     AS last_occurrence
            FROM transactions
            WHERE status = 'FAILED'
              AND txn_date BETWEEN %s AND %s
            GROUP BY error_code, source_system
            ORDER BY failure_count DESC
        """,
        "oracle": """
            SELECT
                error_code,
                source_system,
                COUNT(*)          AS failure_count,
                MIN(txn_date)     AS first_occurrence,
                MAX(txn_date)     AS last_occurrence
            FROM transactions
            WHERE status = 'FAILED'
              AND txn_date BETWEEN :start_date AND :end_date
            GROUP BY error_code, source_system
            ORDER BY failure_count DESC
        """
    },

    "full_audit_report": {
        "description": "Complete audit trail joining transactions, audit_log, and user tables",
        "params":      ["start_date", "end_date"],
        "mysql":  """
            SELECT
                t.txn_id,
                t.txn_date,
                t.file_name,
                t.source_system,
                t.target_system,
                t.status,
                t.error_code,
                t.error_message,
                a.audit_flag,
                a.audit_date,
                a.reviewed_by,
                u.user_name,
                u.department
            FROM transactions t
            LEFT JOIN audit_log  a ON t.txn_id    = a.txn_id
            LEFT JOIN users      u ON t.created_by = u.user_id
            WHERE t.txn_date BETWEEN %s AND %s
            ORDER BY t.txn_date DESC
        """,
        "oracle": """
            SELECT
                t.txn_id,
                t.txn_date,
                t.file_name,
                t.source_system,
                t.target_system,
                t.status,
                t.error_code,
                t.error_message,
                a.audit_flag,
                a.audit_date,
                a.reviewed_by,
                u.user_name,
                u.department
            FROM transactions t
            LEFT JOIN audit_log  a ON t.txn_id    = a.txn_id
            LEFT JOIN users      u ON t.created_by = u.user_id
            WHERE t.txn_date BETWEEN :start_date AND :end_date
            ORDER BY t.txn_date DESC
        """
    }
}


# ── Database connector ────────────────────────────────────────────────────────
class DBConnector:

    def __init__(self):
        self.conn   = None
        self.cursor = None
        self.db_type = DB_TYPE.lower()

    def connect(self):
        if self.db_type == "mysql":
            if not MYSQL_AVAILABLE:
                raise ImportError("mysql-connector-python not installed. Run: pip install mysql-connector-python")
            self.conn   = mysql.connector.connect(**DB_CONFIG)
            self.cursor = self.conn.cursor()
            logger.info("Connected to MySQL")

        elif self.db_type == "oracle":
            if not ORACLE_AVAILABLE:
                raise ImportError("cx_Oracle not installed. Run: pip install cx_Oracle")
            dsn = cx_Oracle.makedsn(DB_CONFIG["host"], DB_CONFIG["port"], service_name=DB_CONFIG["service_name"])
            self.conn   = cx_Oracle.connect(DB_CONFIG["user"], DB_CONFIG["password"], dsn)
            self.cursor = self.conn.cursor()
            logger.info("Connected to Oracle")

        else:
            raise ValueError(f"Unsupported DB_TYPE: '{self.db_type}'. Use 'mysql' or 'oracle'.")

        return self

    def execute(self, query: str, params: tuple = ()) -> Tuple[List[str], List[tuple]]:
        logger.info(f"Executing query | Params: {params}")
        self.cursor.execute(query, params)
        columns = [desc[0] for desc in self.cursor.description]
        rows    = self.cursor.fetchall()
        logger.info(f"Rows returned: {len(rows)}")
        return columns, rows

    def close(self):
        if self.cursor:
            self.cursor.close()
        if self.conn:
            self.conn.close()
        logger.info("DB connection closed")


# ── Exporters ─────────────────────────────────────────────────────────────────
def export_csv(columns: List[str], rows: List[tuple], filepath: str):
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(columns)
        writer.writerows(rows)
    logger.info(f"CSV exported: {filepath}")
    print(f"  📄 CSV saved → {filepath}")


def export_excel(columns: List[str], rows: List[tuple], filepath: str):
    if not EXCEL_AVAILABLE:
        logger.warning("openpyxl not installed — falling back to CSV")
        export_csv(columns, rows, filepath.replace(".xlsx", ".csv"))
        return

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Audit Data"

    # Header row with bold styling
    header_font = openpyxl.styles.Font(bold=True, color="FFFFFF")
    header_fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E79")
    ws.append(columns)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill

    for row in rows:
        ws.append([str(v) if v is not None else "" for v in row])

    # Auto-width columns
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)

    wb.save(filepath)
    logger.info(f"Excel exported: {filepath}")
    print(f"  📊 Excel saved → {filepath}")


def print_table(columns: List[str], rows: List[tuple], max_rows: int = 20):
    """Print a preview table to console."""
    if not rows:
        print("  No data returned.")
        return
    col_widths = [max(len(str(c)), max((len(str(r[i] or "")) for r in rows[:max_rows]), default=0))
                  for i, c in enumerate(columns)]
    col_widths = [min(w, 30) for w in col_widths]
    fmt = "  " + "  ".join(f"{{:<{w}}}" for w in col_widths)
    sep = "  " + "  ".join("-" * w for w in col_widths)
    print(fmt.format(*[c[:30] for c in columns]))
    print(sep)
    for row in rows[:max_rows]:
        print(fmt.format(*[str(v or "")[:30] for v in row]))
    if len(rows) > max_rows:
        print(f"  ... and {len(rows) - max_rows} more rows (see exported file)")


# ── Main extractor ────────────────────────────────────────────────────────────
class AuditExtractor:

    def __init__(self, template_name: str, db: DBConnector):
        if template_name not in QUERY_TEMPLATES:
            raise ValueError(f"Unknown template '{template_name}'. Use --list-templates to see available options.")
        self.template     = QUERY_TEMPLATES[template_name]
        self.template_name = template_name
        self.db           = db

    def run(self, params: tuple, output: str = None, fmt: str = "csv") -> Tuple[List[str], List[tuple]]:
        query = self.template[DB_TYPE.lower()]
        columns, rows = self.db.execute(query, params)

        print(f"\n  Template  : {self.template_name}")
        print(f"  Rows      : {len(rows)}")
        print(f"  Columns   : {len(columns)}\n")
        print_table(columns, rows)

        if output:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = output if "." in output else f"{output}_{self.template_name}_{ts}"
            if fmt == "excel":
                export_excel(columns, rows, filename if filename.endswith(".xlsx") else filename + ".xlsx")
            else:
                export_csv(columns, rows, filename if filename.endswith(".csv") else filename + ".csv")

        return columns, rows


# ── CLI ───────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Audit Data Extraction Toolkit")
    parser.add_argument("--template",       help="Query template to use")
    parser.add_argument("--list-templates", action="store_true", help="List all available templates")
    parser.add_argument("--start",          help="Start date (YYYY-MM-DD)")
    parser.add_argument("--end",            help="End date (YYYY-MM-DD)")
    parser.add_argument("--ids",            help="Comma-separated transaction IDs")
    parser.add_argument("--status",         help="Transaction status filter (e.g. FAILED)")
    parser.add_argument("--output",         help="Output file path (without extension)")
    parser.add_argument("--format",         choices=["csv", "excel"], default="csv",
                        help="Export format (default: csv)")
    args = parser.parse_args()

    if args.list_templates:
        print("\n  Available Query Templates:\n")
        for name, tmpl in QUERY_TEMPLATES.items():
            print(f"  {name:<22}  →  {tmpl['description']}")
            print(f"  {'':22}     Required params: {tmpl['params']}\n")
        return

    if not args.template:
        parser.print_help()
        return

    # Build params tuple based on template
    tmpl_params = QUERY_TEMPLATES[args.template]["params"]
    params: Any

    if "txn_ids" in tmpl_params:
        if not args.ids:
            print("Error: --ids required for this template (e.g. --ids TXN001,TXN002)")
            return
        ids = [i.strip() for i in args.ids.split(",")]
        placeholders = ", ".join(["%s"] * len(ids)) if DB_TYPE == "mysql" \
                       else ", ".join([f":id{i}" for i in range(len(ids))])
        QUERY_TEMPLATES[args.template][DB_TYPE.lower()] = \
            QUERY_TEMPLATES[args.template][DB_TYPE.lower()].replace("{placeholders}", placeholders)
        params = tuple(ids)

    elif "status" in tmpl_params:
        if not args.status:
            print("Error: --status required (e.g. --status FAILED)")
            return
        params = (args.status,)

    else:
        if not args.start or not args.end:
            print("Error: --start and --end required (e.g. --start 2024-01-01 --end 2024-01-31)")
            return
        params = (args.start, args.end)

    db = DBConnector().connect()
    try:
        AuditExtractor(args.template, db).run(params, args.output, args.format)
    finally:
        db.close()


if __name__ == "__main__":
    main()
