"""
db_config.py — Database connection settings
Update these values before running extractor.py
"""

# ── Set DB type: "mysql" or "oracle" ─────────────────────────────────────────
DB_TYPE = "mysql"    # Change to "oracle" if using Oracle DB

# ── MySQL config ──────────────────────────────────────────────────────────────
DB_CONFIG = {
    "host":     "localhost",
    "port":     3306,
    "database": "your_database_name",
    "user":     "your_db_username",
    "password": "your_db_password",
}

# ── Oracle config (use this block instead if DB_TYPE = "oracle") ──────────────
# DB_CONFIG = {
#     "host":         "your_oracle_host",
#     "port":         1521,
#     "service_name": "your_service_name",
#     "user":         "your_db_username",
#     "password":     "your_db_password",
# }
