# 📊 Audit Data Extraction Toolkit

A reusable Python + SQL toolkit for extracting client audit and transaction data from Oracle or MySQL databases. Uses parameterised query templates to handle the most common audit data pull scenarios — date ranges, transaction ID lookups, status filters, failure summaries, and full audit trail reports.

Built to standardise and speed up recurring client audit data requests at Cognizant Technology Solutions.

---

## 📁 Project Structure

```
audit-data-extraction-toolkit/
├── extractor.py        # Main CLI tool — runs queries and exports data
├── db_config.py        # Database connection settings
├── requirements.txt    # Python dependencies
└── README.md
```

---

## ⚙️ Setup

### 1. Clone the repo
```bash
git clone https://github.com/Ramasatyasai1/audit-data-extraction-toolkit.git
cd audit-data-extraction-toolkit
```

### 2. Install dependencies
```bash
pip install -r requirements.txt
```

### 3. Configure your database
Edit `db_config.py` with your host, database name, username, and password.

---

## 🚀 Usage

### List all available templates
```bash
python extractor.py --list-templates
```

### Extract by date range
```bash
python extractor.py --template date_range --start 2024-01-01 --end 2024-01-31 --output audit_jan
```

### Extract specific transaction IDs
```bash
python extractor.py --template txn_id --ids TXN001,TXN002,TXN003 --output txn_lookup
```

### Extract by status
```bash
python extractor.py --template status_filter --status FAILED --output failed_txns
```

### Export as Excel
```bash
python extractor.py --template full_audit_report --start 2024-01-01 --end 2024-03-31 --output q1_report --format excel
```

---

## 📋 Query Templates

| Template | Description | Required Params |
|---|---|---|
| `date_range` | All transactions in a date range | `--start`, `--end` |
| `txn_id` | Specific transactions by ID | `--ids` |
| `status_filter` | Transactions filtered by status | `--status` |
| `failed_summary` | Failure count grouped by error code | `--start`, `--end` |
| `full_audit_report` | Complete audit trail with joins | `--start`, `--end` |

---

## 🛠️ Tech Stack
- **Python 3.8+**
- **mysql-connector-python** or **cx_Oracle** — depending on your DB
- **openpyxl** — for Excel export (optional)

---

## 👤 Author
**Thota Rama Satya Sai**
[github.com/Ramasatyasai1](https://github.com/Ramasatyasai1) | [linkedin.com/in/ramasatyasaithota](https://linkedin.com/in/ramasatyasaithota)
