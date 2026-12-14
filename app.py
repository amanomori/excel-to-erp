"""
app.py - ExcelToERP Micro-Builder: Turn any CSV/Excel spreadsheet into a live Web App & Database.
Run: python app.py  ->  http://127.0.0.1:8080
"""

from __future__ import annotations

import os
from typing import Any

import uvicorn
from fastapi import FastAPI, File, HTTPException, Query, Response, UploadFile
from fastapi.responses import HTMLResponse

from db_engine import (
    delete_row,
    export_table,
    import_dataset,
    insert_row,
    list_tables,
    parse_uploaded_bytes,
    query_rows,
    update_row,
)

app = FastAPI(title="ExcelToERP Micro-Builder", version="1.0.0")

DEMO_HEADERS = ["Order ID", "Client", "Category", "Status", "Units", "Revenue USD", "Owner"]
DEMO_ROWS = [
    ["ORD-1001", "Nordic Roasters GmbH", "Wholesale", "Paid", 45, 2250.00, "Elena"],
    ["ORD-1002", "Veloce Bikes Studio", "Retail", "Pending", 12, 1480.50, "Marcus"],
    ["ORD-1003", "GreenLeaf Organics", "Wholesale", "Shipped", 80, 3920.00, "Elena"],
    ["ORD-1004", "Apex Dental Clinic", "Subscription", "Paid", 6, 890.00, "Daniil"],
    ["ORD-1005", "BrightPath Logistics", "Enterprise", "Invoiced", 120, 6400.00, "Daniil"],
    ["ORD-1006", "Solaris Home EU", "Retail", "Paid", 18, 1790.00, "Marcus"],
]

INDEX_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>ExcelToERP — Spreadsheet to Live Web App</title>
<style>
  :root { --bg:#0f172a; --card:#1e293b; --muted:#94a3b8; --text:#f8fafc; --accent:#38bdf8; --ok:#22c55e; --danger:#ef4444; --border:#334155; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:Inter,system-ui,-apple-system,Segoe UI,Roboto,sans-serif; background:var(--bg); color:var(--text); }
  header { display:flex; align-items:center; justify-content:space-between; padding:16px 24px; border-bottom:1px solid var(--border); background:#0b1220; }
  .brand { font-weight:700; font-size:18px; letter-spacing:-0.02em; }
  .brand span { color:var(--accent); }
  .badge { font-size:12px; padding:4px 10px; border-radius:999px; background:#0ea5e922; color:var(--accent); border:1px solid #0ea5e955; }
  .layout { display:grid; grid-template-columns:260px 1fr; min-height:calc(100vh - 61px); }
  aside { border-right:1px solid var(--border); padding:18px; background:#111827; }
  main { padding:24px; overflow:auto; }
  .btn { cursor:pointer; border:none; border-radius:8px; padding:9px 14px; font-weight:600; font-size:13px; background:var(--accent); color:#082f49; transition:opacity .15s; }
  .btn:hover { opacity:.9; }
  .btn-ghost { background:#1e293b; color:var(--text); border:1px solid var(--border); }
  .btn-danger { background:#7f1d1d; color:#fecaca; }
  .dropzone { border:1.5px dashed var(--border); border-radius:10px; padding:16px; text-align:center; margin-bottom:14px; cursor:pointer; background:#0f172a; }
  .dropzone:hover { border-color:var(--accent); }
  .tbl-item { padding:10px 12px; border-radius:8px; cursor:pointer; margin-bottom:6px; border:1px solid transparent; display:flex; justify-content:space-between; align-items:center; font-size:13px; }
  .tbl-item:hover, .tbl-item.active { background:#1e293b; border-color:var(--border); }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:12px; margin-bottom:18px; }
  .kpi { background:var(--card); border:1px solid var(--border); border-radius:10px; padding:14px 16px; }
  .kpi .lbl { color:var(--muted); font-size:12px; margin-bottom:4px; }
  .kpi .val { font-size:22px; font-weight:700; }
  .toolbar { display:flex; flex-wrap:wrap; gap:10px; align-items:center; justify-content:space-between; margin-bottom:14px; }
  input[type=text], input[type=search] { background:#0f172a; color:var(--text); border:1px solid var(--border); border-radius:8px; padding:9px 12px; font-size:13px; min-width:240px; }
  table { width:100%; border-collapse:collapse; background:var(--card); border-radius:10px; overflow:hidden; font-size:13px; }
  th, td { padding:10px 12px; border-bottom:1px solid var(--border); text-align:left; }
  th { background:#0f172a; color:var(--muted); font-weight:600; cursor:pointer; user-select:none; }
  tr:hover td { background:#273549; }
  .modal-bg { position:fixed; inset:0; background:#000000aa; display:none; align-items:center; justify-content:center; z-index:50; }
  .modal { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:20px; width:min(480px,92vw); max-height:85vh; overflow:auto; }
  .field { margin-bottom:12px; }
  .field label { display:block; font-size:12px; color:var(--muted); margin-bottom:4px; }
  .field input { width:100%; }
  .empty { text-align:center; padding:60px 20px; color:var(--muted); }
</style>
</head>
<body>
<header>
  <div class="brand">ExcelTo<span>ERP</span> Micro-Builder</div>
  <div class="badge">Self-Hosted Web App + SQLite</div>
</header>
<div class="layout">
  <aside>
    <div class="dropzone" onclick="document.getElementById('fileInput').click()">
      <div style="font-weight:600;margin-bottom:4px;">+ Upload .xlsx or .csv</div>
      <div style="font-size:12px;color:var(--muted);">Auto-infers schema &amp; builds CRUD app</div>
      <input id="fileInput" type="file" accept=".csv,.xlsx,.xlsm" style="display:none" onchange="uploadFile(this.files[0])" />
    </div>
    <button class="btn btn-ghost" style="width:100%;margin-bottom:16px;" onclick="loadDemo()">Load Demo ERP Dataset</button>
    <div style="font-size:11px;text-transform:uppercase;color:var(--muted);margin-bottom:8px;letter-spacing:.05em;">Your Databases</div>
    <div id="tableList"></div>
  </aside>
  <main>
    <div id="emptyState" class="empty">
      <h2 style="color:var(--text);">Drop any spreadsheet to launch your Web App</h2>
      <p>Upload a <code>.xlsx</code> or <code>.csv</code> file on the left, or click <b>Load Demo ERP Dataset</b> to see it in action.</p>
    </div>
    <div id="appView" style="display:none;">
      <div class="kpis" id="kpiGrid"></div>
      <div class="toolbar">
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
          <input id="searchBox" type="search" placeholder="Search across all columns..." oninput="refreshRows()" />
          <button class="btn" onclick="openModal()">+ Add Record</button>
        </div>
        <div style="display:flex;gap:8px;">
          <button class="btn btn-ghost" onclick="exportData('xlsx')">Export Excel</button>
          <button class="btn btn-ghost" onclick="exportData('csv')">Export CSV</button>
          <button class="btn btn-ghost" onclick="exportData('json')">Export JSON</button>
        </div>
      </div>
      <div style="overflow:auto;border:1px solid var(--border);border-radius:10px;">
        <table>
          <thead id="thead"></thead>
          <tbody id="tbody"></tbody>
        </table>
      </div>
    </div>
  </main>
</div>

<div id="modalBg" class="modal-bg" onclick="if(event.target===this)closeModal()">
  <div class="modal">
    <h3 id="modalTitle" style="margin-top:0;">Add Record</h3>
    <div id="modalFields"></div>
    <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:16px;">
      <button class="btn btn-ghost" onclick="closeModal()">Cancel</button>
      <button class="btn" onclick="saveRecord()">Save</button>
    </div>
  </div>
</div>

<script>
let currentTable = null, currentMeta = null, editingId = null, sortBy = '_id', sortDir = 'desc';

async function loadTables(selectName) {
  const res = await fetch('/api/tables');
  const tables = await res.json();
  const list = document.getElementById('tableList');
  list.innerHTML = '';
  tables.forEach(t => {
    const div = document.createElement('div');
    div.className = 'tbl-item' + (t.table_name === (selectName || currentTable) ? ' active' : '');
    div.innerHTML = `<span>${t.display_name}</span><span style="color:var(--muted);font-size:11px;">${t.row_count}</span>`;
    div.onclick = () => selectTable(t.table_name);
    list.appendChild(div);
  });
  if (selectName) selectTable(selectName);
  else if (!currentTable && tables.length) selectTable(tables[0].table_name);
}

async function selectTable(name) {
  currentTable = name;
  sortBy = '_id'; sortDir = 'desc';
  document.getElementById('emptyState').style.display = 'none';
  document.getElementById('appView').style.display = 'block';
  await refreshRows();
  await loadTables();
}

async function refreshRows() {
  if (!currentTable) return;
  const q = encodeURIComponent(document.getElementById('searchBox').value || '');
  const res = await fetch(`/api/tables/${currentTable}/rows?search=${q}&sort_by=${sortBy}&sort_dir=${sortDir}`);
  const data = await res.json();
  currentMeta = data.meta;

  document.getElementById('kpiGrid').innerHTML = data.kpis.map(k =>
    `<div class="kpi"><div class="lbl">${k.label}</div><div class="val">${Number(k.value).toLocaleString()}</div></div>`
  ).join('');

  const cols = currentMeta.columns;
  document.getElementById('thead').innerHTML = '<tr>' +
    cols.map(c => `<th onclick="toggleSort('${c.name}')">${c.label} ${sortBy===c.name?(sortDir==='asc'?'▲':'▼'):''}</th>`).join('') +
    '<th style="width:130px;">Actions</th></tr>';

  document.getElementById('tbody').innerHTML = data.rows.map(r => '<tr>' +
    cols.map(c => `<td>${r[c.name] ?? ''}</td>`).join('') +
    `<td><button class="btn btn-ghost" style="padding:4px 8px;font-size:12px;" onclick='openModal(${JSON.stringify(r)})'>Edit</button> ` +
    `<button class="btn btn-danger" style="padding:4px 8px;font-size:12px;" onclick="delRow(${r._id})">Del</button></td></tr>`
  ).join('');
}

function toggleSort(col) {
  if (sortBy === col) sortDir = sortDir === 'asc' ? 'desc' : 'asc';
  else { sortBy = col; sortDir = 'asc'; }
  refreshRows();
}

async function uploadFile(file) {
  if (!file) return;
  const fd = new FormData();
  fd.append('file', file);
  const res = await fetch('/api/upload', { method:'POST', body:fd });
  if (!res.ok) { alert('Upload failed: ' + await res.text()); return; }
  const created = await res.json();
  await loadTables(created.table_name);
}

async function loadDemo() {
  const res = await fetch('/api/demo', { method:'POST' });
  const created = await res.json();
  await loadTables(created.table_name);
}

function openModal(row = null) {
  editingId = row ? row._id : null;
  document.getElementById('modalTitle').textContent = row ? `Edit Record #${editingId}` : 'Add New Record';
  document.getElementById('modalFields').innerHTML = currentMeta.columns.map(c =>
    `<div class="field"><label>${c.label} (${c.type})</label>` +
    `<input type="text" id="f_${c.name}" value="${row && row[c.name] != null ? String(row[c.name]).replace(/"/g,'&quot;') : ''}" /></div>`
  ).join('');
  document.getElementById('modalBg').style.display = 'flex';
}
function closeModal() { document.getElementById('modalBg').style.display = 'none'; }

async function saveRecord() {
  const payload = {};
  currentMeta.columns.forEach(c => payload[c.name] = document.getElementById('f_' + c.name).value);
  const url = editingId ? `/api/tables/${currentTable}/rows/${editingId}` : `/api/tables/${currentTable}/rows`;
  const method = editingId ? 'PUT' : 'POST';
  await fetch(url, { method, headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload) });
  closeModal();
  await refreshRows();
  await loadTables();
}

async function delRow(id) {
  if (!confirm('Delete this record?')) return;
  await fetch(`/api/tables/${currentTable}/rows/${id}`, { method:'DELETE' });
  await refreshRows();
  await loadTables();
}

function exportData(fmt) {
  if (!currentTable) return;
  window.location.href = `/api/tables/${currentTable}/export?fmt=${fmt}`;
}

loadTables();
</script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return INDEX_HTML


@app.get("/api/tables")
def api_list_tables() -> list[dict[str, Any]]:
    return list_tables()


@app.post("/api/demo")
def api_load_demo() -> dict[str, Any]:
    return import_dataset("Demo_Orders_ERP.xlsx", DEMO_HEADERS, DEMO_ROWS)


@app.post("/api/upload")
async def api_upload(file: UploadFile = File(...)) -> dict[str, Any]:
    raw = await file.read()
    try:
        headers, rows = parse_uploaded_bytes(file.filename or "upload.csv", raw)
        return import_dataset(file.filename or "Uploaded Sheet", headers, rows)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.get("/api/tables/{table_name}/rows")
def api_rows(
    table_name: str,
    search: str = Query(default=""),
    sort_by: str = Query(default="_id"),
    sort_dir: str = Query(default="desc"),
) -> dict[str, Any]:
    try:
        return query_rows(table_name, search=search, sort_by=sort_by, sort_dir=sort_dir)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@app.post("/api/tables/{table_name}/rows")
def api_insert(table_name: str, payload: dict[str, Any]) -> dict[str, Any]:
    row_id = insert_row(table_name, payload)
    return {"id": row_id}


@app.put("/api/tables/{table_name}/rows/{row_id}")
def api_update(table_name: str, row_id: int, payload: dict[str, Any]) -> dict[str, Any]:
    update_row(table_name, row_id, payload)
    return {"ok": True}


@app.delete("/api/tables/{table_name}/rows/{row_id}")
def api_delete(table_name: str, row_id: int) -> dict[str, Any]:
    delete_row(table_name, row_id)
    return {"ok": True}


@app.get("/api/tables/{table_name}/export")
def api_export(table_name: str, fmt: str = Query(default="csv")) -> Response:
    data, mime, filename = export_table(table_name, fmt=fmt)
    return Response(
        content=data,
        media_type=mime,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    uvicorn.run("app:app", host="127.0.0.1", port=port, reload=False)
