# ExcelToERP — Spreadsheet to Live Web ERP & SQLite Dashboard

Turn any messy `.xlsx` or `.csv` spreadsheet (inventory, orders, CRM leads, invoices, fleet schedules) into a clean, searchable, editable **Web App + SQLite Database + KPI Dashboard** in seconds.

## Key Features
- **Automatic Schema Inference**: Upload `.xlsx` or `.csv` and automatically generate typed SQLite tables (`INTEGER`, `REAL`, `TEXT`) with safe identifier sanitization.
- **Full CRUD & Search UI**: Instant full-text search, column sorting, Add/Edit/Delete forms, and automatic numeric KPI totals.
- **1-Click Export**: Export any live table back to `.xlsx`, `.csv`, or `.json`.
- **Zero Cloud Lock-in**: Runs locally or in Docker on any VPS.

## Quick Start (Local)
```bash
pip install -r requirements.txt
python app.py
# Open http://127.0.0.1:8080
```

## Quick Start (Docker)
```bash
docker build -t excel-to-erp .
docker run -p 8080:8080 -v $(pwd)/data:/app/data excel-to-erp
```

## Author
**Daniil Hiundohdu** — Vibe Coder / AI Developer  
Telegram: [@tucktuc](https://t.me/tucktuc) · Email: danigun1248@gmail.com
