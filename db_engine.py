"""
db_engine.py - Automatic CSV/Excel -> SQLite Schema Inference, CRUD, KPIs & Export Engine.
"""

from __future__ import annotations

import csv
import io
import json
import re
import sqlite3
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook

DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "erp.db"

RE_SAFE_IDENT = re.compile(r"[^a-zA-Z0-9_]+")


def sanitize_ident(name: str, fallback: str = "col") -> str:
    clean = RE_SAFE_IDENT.sub("_", str(name or "").strip().lower()).strip("_")
    if not clean or clean[0].isdigit():
        clean = f"{fallback}_{clean}" if clean else fallback
    if clean in ("id", "_id", "rowid"):
        clean = f"src_{clean}"
    return clean[:50]


def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS _erp_tables (
            table_name TEXT PRIMARY KEY,
            display_name TEXT NOT NULL,
            columns_json TEXT NOT NULL,
            row_count INTEGER NOT NULL DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
    return conn


def _parse_number(val: Any) -> tuple[str, Any]:
    if val is None or str(val).strip() == "":
        return "EMPTY", None
    s = str(val).strip().replace(",", "").replace("$", "").replace("€", "").replace("£", "")
    try:
        iv = int(s)
        return "INTEGER", iv
    except ValueError:
        pass
    try:
        fv = float(s)
        return "REAL", fv
    except ValueError:
        return "TEXT", str(val).strip()


def infer_columns(headers: list[str], rows: list[list[Any]]) -> list[dict[str, str]]:
    used: set[str] = set()
    cols: list[dict[str, str]] = []
    for idx, raw_h in enumerate(headers):
        base = sanitize_ident(raw_h, f"col_{idx + 1}")
        name = base
        n = 2
        while name in used:
            name = f"{base}_{n}"
            n += 1
        used.add(name)

        seen_types: set[str] = set()
        for r in rows[:200]:
            v = r[idx] if idx < len(r) else None
            t, _ = _parse_number(v)
            if t != "EMPTY":
                seen_types.add(t)

        if not seen_types or "TEXT" in seen_types:
            sql_type = "TEXT"
        elif "REAL" in seen_types:
            sql_type = "REAL"
        else:
            sql_type = "INTEGER"

        cols.append({"name": name, "label": str(raw_h or name).strip() or name, "type": sql_type})
    return cols


def parse_uploaded_bytes(filename: str, content: bytes) -> tuple[list[str], list[list[Any]]]:
    lower = filename.lower()
    if lower.endswith(".xlsx") or lower.endswith(".xlsm"):
        wb = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
        ws = wb.active
        all_rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        text = content.decode("utf-8-sig", errors="replace")
        reader = csv.reader(io.StringIO(text))
        all_rows = [r for r in reader]

    non_empty = [r for r in all_rows if any(c is not None and str(c).strip() != "" for c in r)]
    if len(non_empty) < 1:
        raise ValueError("Uploaded file is empty.")
    headers = [str(c).strip() if c is not None else f"Column {i + 1}" for i, c in enumerate(non_empty[0])]
    data_rows = non_empty[1:]
    return headers, data_rows


def import_dataset(display_name: str, headers: list[str], rows: list[list[Any]]) -> dict[str, Any]:
    cols = infer_columns(headers, rows)
    base_tbl = "t_" + sanitize_ident(Path(display_name).stem, "sheet")
    conn = get_conn()
    try:
        tbl = base_tbl
        suffix = 2
        while conn.execute("SELECT 1 FROM _erp_tables WHERE table_name = ?", (tbl,)).fetchone():
            tbl = f"{base_tbl}_{suffix}"
            suffix += 1

        col_defs = ", ".join(f'"{c["name"]}" {c["type"]}' for c in cols)
        conn.execute(f'CREATE TABLE "{tbl}" (_id INTEGER PRIMARY KEY AUTOINCREMENT, {col_defs})')

        placeholders = ", ".join("?" for _ in cols)
        col_names = ", ".join(f'"{c["name"]}"' for c in cols)
        insert_sql = f'INSERT INTO "{tbl}" ({col_names}) VALUES ({placeholders})'

        batch: list[tuple[Any, ...]] = []
        for r in rows:
            vals = []
            for idx, c in enumerate(cols):
                raw_v = r[idx] if idx < len(r) else None
                if raw_v is None or str(raw_v).strip() == "":
                    vals.append(None)
                elif c["type"] in ("INTEGER", "REAL"):
                    _, parsed = _parse_number(raw_v)
                    vals.append(parsed)
                else:
                    vals.append(str(raw_v).strip())
            batch.append(tuple(vals))

        if batch:
            conn.executemany(insert_sql, batch)

        conn.execute(
            "INSERT INTO _erp_tables (table_name, display_name, columns_json, row_count) VALUES (?, ?, ?, ?)",
            (tbl, display_name, json.dumps(cols), len(batch)),
        )
        conn.commit()
        return {"table_name": tbl, "display_name": display_name, "columns": cols, "row_count": len(batch)}
    finally:
        conn.close()


def list_tables() -> list[dict[str, Any]]:
    conn = get_conn()
    try:
        rows = conn.execute("SELECT table_name, display_name, columns_json, row_count, created_at FROM _erp_tables ORDER BY created_at DESC").fetchall()
        return [
            {
                "table_name": r["table_name"],
                "display_name": r["display_name"],
                "columns": json.loads(r["columns_json"]),
                "row_count": r["row_count"],
                "created_at": r["created_at"],
            }
            for r in rows
        ]
    finally:
        conn.close()


def get_table_meta(table_name: str) -> dict[str, Any]:
    conn = get_conn()
    try:
        r = conn.execute("SELECT * FROM _erp_tables WHERE table_name = ?", (table_name,)).fetchone()
        if not r:
            raise KeyError(f"Table '{table_name}' not found")
        return {
            "table_name": r["table_name"],
            "display_name": r["display_name"],
            "columns": json.loads(r["columns_json"]),
            "row_count": r["row_count"],
        }
    finally:
        conn.close()


def query_rows(table_name: str, search: str = "", sort_by: str = "_id", sort_dir: str = "desc", limit: int = 200) -> dict[str, Any]:
    meta = get_table_meta(table_name)
    cols = meta["columns"]
    valid_cols = {"_id"} | {c["name"] for c in cols}
    order_col = sort_by if sort_by in valid_cols else "_id"
    direction = "ASC" if sort_dir.lower() == "asc" else "DESC"

    conn = get_conn()
    try:
        params: list[Any] = []
        where_sql = ""
        if search.strip():
            like = f"%{search.strip()}%"
            clauses = [f'CAST("{c["name"]}" AS TEXT) LIKE ?' for c in cols]
            where_sql = "WHERE " + " OR ".join(clauses)
            params.extend([like] * len(cols))

        sql = f'SELECT * FROM "{table_name}" {where_sql} ORDER BY "{order_col}" {direction} LIMIT ?'
        rows = [dict(r) for r in conn.execute(sql, (*params, limit)).fetchall()]
        total = conn.execute(f'SELECT COUNT(*) FROM "{table_name}" {where_sql}', params).fetchone()[0]

        # Compute quick numeric KPIs (up to 3 numeric columns)
        kpis: list[dict[str, Any]] = [{"label": "Total Records", "value": total}]
        for c in cols:
            if c["type"] in ("INTEGER", "REAL") and len(kpis) < 4:
                agg = conn.execute(
                    f'SELECT SUM("{c["name"]}"), AVG("{c["name"]}") FROM "{table_name}" {where_sql}', params
                ).fetchone()
                if agg and agg[0] is not None:
                    kpis.append({"label": f"Sum {c['label']}", "value": round(float(agg[0]), 2)})

        return {"meta": meta, "rows": rows, "total": total, "kpis": kpis}
    finally:
        conn.close()


def insert_row(table_name: str, payload: dict[str, Any]) -> int:
    meta = get_table_meta(table_name)
    cols = meta["columns"]
    col_names = ", ".join(f'"{c["name"]}"' for c in cols)
    placeholders = ", ".join("?" for _ in cols)
    vals = []
    for c in cols:
        v = payload.get(c["name"])
        if v is None or str(v).strip() == "":
            vals.append(None)
        elif c["type"] in ("INTEGER", "REAL"):
            _, parsed = _parse_number(v)
            vals.append(parsed)
        else:
            vals.append(str(v).strip())
    conn = get_conn()
    try:
        cur = conn.execute(f'INSERT INTO "{table_name}" ({col_names}) VALUES ({placeholders})', vals)
        conn.execute("UPDATE _erp_tables SET row_count = row_count + 1 WHERE table_name = ?", (table_name,))
        conn.commit()
        return int(cur.lastrowid)
    finally:
        conn.close()


def update_row(table_name: str, row_id: int, payload: dict[str, Any]) -> None:
    meta = get_table_meta(table_name)
    cols = meta["columns"]
    sets = ", ".join(f'"{c["name"]}" = ?' for c in cols)
    vals = []
    for c in cols:
        v = payload.get(c["name"])
        if v is None or str(v).strip() == "":
            vals.append(None)
        elif c["type"] in ("INTEGER", "REAL"):
            _, parsed = _parse_number(v)
            vals.append(parsed)
        else:
            vals.append(str(v).strip())
    vals.append(row_id)
    conn = get_conn()
    try:
        conn.execute(f'UPDATE "{table_name}" SET {sets} WHERE _id = ?', vals)
        conn.commit()
    finally:
        conn.close()


def delete_row(table_name: str, row_id: int) -> None:
    get_table_meta(table_name)
    conn = get_conn()
    try:
        cur = conn.execute(f'DELETE FROM "{table_name}" WHERE _id = ?', (row_id,))
        if cur.rowcount:
            conn.execute("UPDATE _erp_tables SET row_count = MAX(0, row_count - 1) WHERE table_name = ?", (table_name,))
        conn.commit()
    finally:
        conn.close()


def export_table(table_name: str, fmt: str = "csv") -> tuple[bytes, str, str]:
    data = query_rows(table_name, limit=100_000)
    cols = data["meta"]["columns"]
    rows = data["rows"]
    stem = sanitize_ident(data["meta"]["display_name"], table_name)

    if fmt == "json":
        clean = [{c["label"]: r.get(c["name"]) for c in cols} for r in rows]
        return json.dumps(clean, indent=2, ensure_ascii=False).encode("utf-8"), "application/json", f"{stem}.json"

    if fmt == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = "Export"
        ws.append([c["label"] for c in cols])
        for r in rows:
            ws.append([r.get(c["name"]) for c in cols])
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", f"{stem}.xlsx"

    out = io.StringIO()
    writer = csv.writer(out)
    writer.writerow([c["label"] for c in cols])
    for r in rows:
        writer.writerow([r.get(c["name"]) for c in cols])
    return out.getvalue().encode("utf-8-sig"), "text/csv", f"{stem}.csv"
