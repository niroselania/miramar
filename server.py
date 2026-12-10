from __future__ import annotations

import io
import json
import os
import sqlite3
import zipfile
from datetime import datetime
from email.parser import BytesParser
from email.policy import HTTP
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try:
    import openpyxl
except Exception as exc:  # pragma: no cover - startup guard
    openpyxl = None
    OPENPYXL_ERROR = exc
else:
    OPENPYXL_ERROR = None


APP_DIR = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("MIRAMAR_DB", APP_DIR / "miramar.db"))
EXPORT_DIR = Path(os.environ.get("MIRAMAR_EXPORT_DIR", APP_DIR / "exports"))
DEFAULT_EXCEL = Path(r"C:\Users\ARIEL-ROSETI\Downloads\Miramar\Servicio Miramar 2026.xlsx")

MONTHS = [
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]

CATEGORIES = ["EDEA", "GAS", "EXPENSAS", "MGA COCHERA", "MGA DPTO"]


def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS expenses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                month_name TEXT NOT NULL,
                category TEXT NOT NULL,
                amount REAL NOT NULL DEFAULT 0,
                notes TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL,
                UNIQUE(year, month, category)
            );

            CREATE TABLE IF NOT EXISTS property_notes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                label TEXT NOT NULL,
                value TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            """
        )


def now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def money(value: Any) -> float:
    if value in (None, ""):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def infer_year(sheet_name: str) -> int:
    for token in sheet_name.replace("-", " ").split():
        if token.isdigit() and len(token) == 4:
            return int(token)
    return datetime.now().year


def import_workbook(data: bytes, source_name: str = "Excel cargado") -> dict[str, Any]:
    if openpyxl is None:
        raise RuntimeError(f"openpyxl no esta disponible: {OPENPYXL_ERROR}")

    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    imported = 0
    notes = 0

    with db() as conn:
        for ws in wb.worksheets:
            headers = [cell.value for cell in ws[3]] if ws.max_row >= 3 else []
            if "Periodo" in headers and "EDEA" in headers:
                year = infer_year(ws.title)
                header_map = {str(v).strip(): idx + 1 for idx, v in enumerate(headers) if v}
                for row in range(4, ws.max_row + 1):
                    month_name = ws.cell(row, header_map["Periodo"]).value
                    if month_name not in MONTHS:
                        continue
                    month = MONTHS.index(month_name) + 1
                    for category in CATEGORIES:
                        col = header_map.get(category)
                        if not col:
                            continue
                        value = money(ws.cell(row, col).value)
                        conn.execute(
                            """
                            INSERT INTO expenses (year, month, month_name, category, amount, notes, updated_at)
                            VALUES (?, ?, ?, ?, ?, '', ?)
                            ON CONFLICT(year, month, category)
                            DO UPDATE SET amount = excluded.amount, updated_at = excluded.updated_at
                            """,
                            (year, month, month_name, category, value, now()),
                        )
                        imported += 1
            elif ws.title.lower().startswith("inmobiliario"):
                conn.execute("DELETE FROM property_notes")
                for row in ws.iter_rows(values_only=True):
                    values = [str(v).strip() for v in row if v not in (None, "")]
                    if not values:
                        continue
                    conn.execute(
                        "INSERT INTO property_notes (label, value, updated_at) VALUES (?, ?, ?)",
                        (values[0], " | ".join(values[1:]) if len(values) > 1 else "", now()),
                    )
                    notes += 1

    return {"source": source_name, "expenses": imported, "notes": notes}


def seed_default_if_empty() -> None:
    with db() as conn:
        count = conn.execute("SELECT COUNT(*) FROM expenses").fetchone()[0]
    if count == 0 and DEFAULT_EXCEL.exists():
        import_workbook(DEFAULT_EXCEL.read_bytes(), DEFAULT_EXCEL.name)


def rows_to_dicts(rows: list[sqlite3.Row]) -> list[dict[str, Any]]:
    return [dict(row) for row in rows]


def get_dashboard() -> dict[str, Any]:
    with db() as conn:
        expense_rows = rows_to_dicts(
            conn.execute(
                """
                SELECT * FROM expenses
                ORDER BY year DESC, month ASC,
                CASE category
                    WHEN 'EDEA' THEN 1
                    WHEN 'GAS' THEN 2
                    WHEN 'EXPENSAS' THEN 3
                    WHEN 'MGA COCHERA' THEN 4
                    WHEN 'MGA DPTO' THEN 5
                    ELSE 99
                END
                """
            ).fetchall()
        )
        notes = rows_to_dicts(conn.execute("SELECT * FROM property_notes ORDER BY id").fetchall())

    by_month: dict[str, dict[str, Any]] = {}
    by_category = {category: 0.0 for category in CATEGORIES}
    total = 0.0

    for row in expense_rows:
        key = f"{row['year']}-{row['month']:02d}"
        bucket = by_month.setdefault(
            key,
            {
                "year": row["year"],
                "month": row["month"],
                "month_name": row["month_name"],
                "categories": {category: 0.0 for category in CATEGORIES},
                "total": 0.0,
                "half": 0.0,
            },
        )
        amount = float(row["amount"] or 0)
        bucket["categories"][row["category"]] = amount
        bucket["total"] += amount
        bucket["half"] = bucket["total"] / 2
        by_category[row["category"]] = by_category.get(row["category"], 0) + amount
        total += amount

    months = sorted(by_month.values(), key=lambda item: (item["year"], item["month"]))
    years = sorted({row["year"] for row in expense_rows}, reverse=True)
    return {
        "expenses": expense_rows,
        "months": months,
        "categories": CATEGORIES,
        "byCategory": by_category,
        "total": total,
        "halfTotal": total / 2,
        "years": years,
        "notes": notes,
    }


def upsert_expense(payload: dict[str, Any]) -> dict[str, Any]:
    year = int(payload.get("year") or datetime.now().year)
    month = int(payload.get("month") or 1)
    category = str(payload.get("category") or "").strip().upper()
    if category not in CATEGORIES:
        raise ValueError("Categoria invalida")
    if not 1 <= month <= 12:
        raise ValueError("Mes invalido")
    amount = money(payload.get("amount"))
    notes = str(payload.get("notes") or "").strip()
    entries = [(year, month, amount)]

    if category in ("EXPENSAS", "EDEA"):
        next_year = year + 1 if month == 12 else year
        next_month = 1 if month == 12 else month + 1
        half_amount = amount / 2
        entries = [(year, month, half_amount), (next_year, next_month, half_amount)]

    with db() as conn:
        for entry_year, entry_month, entry_amount in entries:
            conn.execute(
                """
                INSERT INTO expenses (year, month, month_name, category, amount, notes, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(year, month, category)
                DO UPDATE SET amount = excluded.amount, notes = excluded.notes, updated_at = excluded.updated_at
                """,
                (entry_year, entry_month, MONTHS[entry_month - 1], category, entry_amount, notes, now()),
            )
    return {"ok": True, "split": len(entries) == 2}


def update_expense(payload: dict[str, Any]) -> dict[str, Any]:
    """Edita un registro existente tal cual (sin dividir en dos meses)."""
    expense_id = int(payload.get("id") or 0)
    year = int(payload.get("year") or datetime.now().year)
    month = int(payload.get("month") or 1)
    category = str(payload.get("category") or "").strip().upper()
    if category not in CATEGORIES:
        raise ValueError("Categoria invalida")
    if not 1 <= month <= 12:
        raise ValueError("Mes invalido")
    amount = money(payload.get("amount"))
    notes = str(payload.get("notes") or "").strip()
    with db() as conn:
        current = conn.execute("SELECT * FROM expenses WHERE id = ?", (expense_id,)).fetchone()
        if current is None:
            raise ValueError("El registro ya no existe")
        if (current["year"], current["month"], current["category"]) != (year, month, category):
            conn.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
        conn.execute(
            """
            INSERT INTO expenses (year, month, month_name, category, amount, notes, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(year, month, category)
            DO UPDATE SET amount = excluded.amount, notes = excluded.notes, updated_at = excluded.updated_at
            """,
            (year, month, MONTHS[month - 1], category, amount, notes, now()),
        )
    return {"ok": True}


def delete_expense(expense_id: int) -> dict[str, Any]:
    with db() as conn:
        conn.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
    return {"ok": True}


def export_xlsx() -> Path:
    out = EXPORT_DIR / f"miramar_gastos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    out.write_bytes(export_xlsx_bytes())
    return out


def export_xlsx_bytes() -> bytes:
    if openpyxl is None:
        raise RuntimeError(f"openpyxl no esta disponible: {OPENPYXL_ERROR}")

    data = get_dashboard()
    years = data["years"] or [datetime.now().year]
    months_by_year = {
        year: {month: {category: 0 for category in CATEGORIES} for month in range(1, 13)}
        for year in years
    }
    for item in data["months"]:
        year = item["year"]
        months_by_year.setdefault(year, {month: {category: 0 for category in CATEGORIES} for month in range(1, 13)})
        months_by_year[year][item["month"]] = item["categories"]

    wb = openpyxl.Workbook()
    for sheet_index, year in enumerate(sorted(months_by_year)):
        ws = wb.active if sheet_index == 0 else wb.create_sheet()
        ws.title = f"Miramar {year}"
        headers = ["Periodo", *CATEGORIES, "Total", "/2", "", "TOTAL 2 MESES"]
        ws.append(["Servicios Dpto"])
        ws.append([])
        ws.append(headers)

        for month in range(1, 13):
            row_num = month + 3
            values = months_by_year[year][month]
            ws.append(
                [
                    MONTHS[month - 1],
                    *[values.get(category, 0) or None for category in CATEGORIES],
                    f"=SUM(B{row_num}:F{row_num})",
                    f"=SUM(G{row_num}/2)",
                    None,
                    f"=SUM(H{row_num}:H{row_num + 1})" if month % 2 == 1 else None,
                ]
            )

        widths = [16, 14, 14, 16, 16, 16, 14, 14, 5, 18]
        for col, width in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width
        for row in ws.iter_rows(min_row=4, max_row=15, min_col=2, max_col=10):
            for cell in row:
                cell.number_format = '"$"#,##0'
        for cell in ws[3]:
            cell.font = openpyxl.styles.Font(bold=True)

    notes_ws = wb.create_sheet("inmobiliario")
    notes_ws.append(["Dato", "Detalle"])
    for note in data["notes"]:
        notes_ws.append([note["label"], note["value"]])
    notes_ws.column_dimensions["A"].width = 38
    notes_ws.column_dimensions["B"].width = 60

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def parse_multipart_file(headers: Any, body: bytes) -> tuple[str, bytes] | None:
    """Devuelve (nombre, contenido) del campo 'file' de un form multipart."""
    content_type = headers.get("Content-Type", "")
    message = BytesParser(policy=HTTP).parsebytes(
        f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("utf-8") + body
    )
    if not message.is_multipart():
        return None
    for part in message.iter_parts():
        if part.get_param("name", header="content-disposition") == "file":
            filename = part.get_filename() or ""
            if filename:
                return filename, part.get_payload(decode=True) or b""
    return None


INDEX_HTML = r"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="theme-color" content="#0e7490">
  <title>Miramar · Gastos del depto</title>
  <style>
    :root {
      color-scheme: light dark;
      --bg: #f3f7f9;
      --panel: #ffffff;
      --panel-2: #f8fbfc;
      --ink: #1b2b3a;
      --muted: #6a7b8c;
      --line: #e2e9ef;
      --sea: #0e7490;
      --sea-2: #0891b2;
      --sea-soft: #e0f4f8;
      --sand: #f6e7c8;
      --ok: #15803d;
      --danger: #c2410c;
      --danger-soft: #fff1ea;
      --shadow: 0 1px 2px rgba(16,42,67,.05), 0 6px 20px rgba(16,42,67,.06);
      --radius: 16px;
      --c-edea: #f59e0b;
      --c-gas: #ef4444;
      --c-expensas: #6366f1;
      --c-cochera: #14b8a6;
      --c-dpto: #ec4899;
    }
    @media (prefers-color-scheme: dark) {
      :root {
        --bg: #0f1a22;
        --panel: #15232e;
        --panel-2: #1a2b37;
        --ink: #e6eef4;
        --muted: #93a6b6;
        --line: #26394a;
        --sea-soft: #123744;
        --danger-soft: #3a2119;
        --shadow: 0 1px 2px rgba(0,0,0,.3), 0 6px 20px rgba(0,0,0,.25);
      }
    }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body {
      margin: 0;
      font-family: "Segoe UI", Inter, system-ui, -apple-system, Roboto, Arial, sans-serif;
      background: var(--bg);
      color: var(--ink);
      line-height: 1.4;
    }
    button, input, select { font: inherit; color: inherit; }

    /* ---------- Hero ---------- */
    .hero {
      position: relative;
      color: #fff;
      background: linear-gradient(135deg, #0e7490 0%, #0891b2 55%, #38bdf8 100%);
      padding: 26px clamp(16px, 4vw, 48px) 70px;
      overflow: hidden;
    }
    .hero::after {
      content: "";
      position: absolute; inset-inline: 0; bottom: -1px; height: 46px;
      background: var(--bg);
      -webkit-mask: radial-gradient(60px 26px at 60px 0, transparent 98%, #000) 0 0/120px 46px repeat-x;
              mask: radial-gradient(60px 26px at 60px 0, transparent 98%, #000) 0 0/120px 46px repeat-x;
    }
    .hero-inner {
      max-width: 1200px; margin: 0 auto;
      display: flex; flex-wrap: wrap; gap: 16px;
      align-items: center; justify-content: space-between;
    }
    .brand { display: flex; align-items: center; gap: 14px; }
    .brand .logo {
      width: 52px; height: 52px; border-radius: 14px;
      display: grid; place-items: center; font-size: 28px;
      background: rgba(255,255,255,.18); backdrop-filter: blur(4px);
    }
    .brand h1 { margin: 0; font-size: clamp(22px, 3vw, 30px); font-weight: 750; }
    .brand p { margin: 2px 0 0; opacity: .85; font-size: 14px; }
    .hero-actions { display: flex; flex-wrap: wrap; gap: 10px; }
    .btn {
      display: inline-flex; align-items: center; justify-content: center; gap: 8px;
      min-height: 42px; padding: 9px 16px;
      border-radius: 12px; border: 1px solid var(--line);
      background: var(--panel); color: var(--ink);
      font-weight: 650; cursor: pointer; text-decoration: none;
      transition: transform .08s ease, background .15s ease, box-shadow .15s ease;
    }
    .btn:hover { box-shadow: var(--shadow); }
    .btn:active { transform: translateY(1px); }
    .btn:disabled { opacity: .6; cursor: progress; }
    .btn.primary { background: var(--sea); border-color: var(--sea); color: #fff; }
    .btn.primary:hover { background: var(--sea-2); }
    .btn.glass { background: rgba(255,255,255,.16); border-color: rgba(255,255,255,.35); color: #fff; }
    .btn.glass:hover { background: rgba(255,255,255,.26); }
    .btn.ghost { background: transparent; }
    .btn.danger { background: var(--danger-soft); color: var(--danger); border-color: transparent; }
    .btn.sm { min-height: 34px; padding: 6px 12px; border-radius: 10px; font-size: 14px; }
    .btn.icon { min-height: 34px; width: 34px; padding: 0; border-radius: 10px; }

    /* ---------- Layout ---------- */
    main {
      max-width: 1200px; margin: -46px auto 0; position: relative; z-index: 1;
      padding: 0 clamp(16px, 4vw, 48px) 60px;
      display: grid; gap: 20px;
    }
    .card {
      background: var(--panel); border: 1px solid var(--line);
      border-radius: var(--radius); box-shadow: var(--shadow);
    }
    .card-head {
      display: flex; flex-wrap: wrap; gap: 12px; align-items: center; justify-content: space-between;
      padding: 18px 20px 0;
    }
    .card-head h2 { margin: 0; font-size: 18px; display: flex; align-items: center; gap: 8px; }
    .card-body { padding: 18px 20px 20px; }
    .muted { color: var(--muted); }

    /* ---------- Formulario ---------- */
    .cat-picker { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 16px; }
    .cat-picker input { position: absolute; opacity: 0; pointer-events: none; }
    .cat-picker label {
      display: inline-flex; align-items: center; gap: 8px;
      padding: 9px 14px; border-radius: 999px; cursor: pointer;
      border: 1.5px solid var(--line); background: var(--panel-2);
      font-weight: 600; font-size: 14px; user-select: none;
      transition: all .15s ease;
    }
    .cat-picker label:hover { border-color: var(--c); }
    .cat-picker input:checked + label {
      border-color: var(--c); background: color-mix(in srgb, var(--c) 14%, var(--panel));
      box-shadow: 0 0 0 3px color-mix(in srgb, var(--c) 18%, transparent);
    }
    .cat-picker input:focus-visible + label { outline: 2px solid var(--sea); outline-offset: 2px; }
    .fields {
      display: grid; gap: 12px;
      grid-template-columns: 110px 160px 190px minmax(180px, 1fr) auto;
      align-items: end;
    }
    .field { display: grid; gap: 6px; font-size: 13px; font-weight: 600; color: var(--muted); }
    .field input, .field select {
      width: 100%; min-height: 44px; padding: 10px 12px;
      border: 1.5px solid var(--line); border-radius: 12px;
      background: var(--panel-2); color: var(--ink); font-size: 15px; font-weight: 500;
      transition: border-color .15s ease, box-shadow .15s ease;
    }
    .field input:focus, .field select:focus {
      outline: none; border-color: var(--sea); box-shadow: 0 0 0 3px var(--sea-soft);
    }
    .money-input { position: relative; }
    .money-input span { position: absolute; inset-inline-start: 12px; top: 50%; transform: translateY(-50%); color: var(--muted); font-weight: 600; }
    .money-input input { padding-inline-start: 26px; font-size: 17px; font-weight: 650; }
    .hint {
      margin-top: 14px; padding: 10px 14px; border-radius: 12px;
      background: var(--sea-soft); color: var(--ink); font-size: 14px;
      display: none; align-items: center; gap: 8px;
    }
    .hint.show { display: flex; }
    .editing-banner {
      display: none; margin-bottom: 14px; padding: 10px 14px; border-radius: 12px;
      background: color-mix(in srgb, var(--c-edea) 16%, var(--panel)); font-size: 14px;
      align-items: center; justify-content: space-between; gap: 10px;
    }
    .editing-banner.show { display: flex; }

    /* ---------- Selector de año / vista ---------- */
    .toolbar { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    .seg {
      display: inline-flex; padding: 4px; gap: 4px; border-radius: 12px;
      background: var(--panel-2); border: 1px solid var(--line);
    }
    .seg button {
      border: 0; background: transparent; padding: 7px 14px; border-radius: 9px;
      font-weight: 650; font-size: 14px; color: var(--muted); cursor: pointer;
    }
    .seg button.active { background: var(--panel); color: var(--sea); box-shadow: var(--shadow); }

    /* ---------- Tarjetas de meses ---------- */
    .months { display: grid; gap: 14px; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); }
    .month {
      border: 1px solid var(--line); border-radius: 14px; background: var(--panel-2);
      padding: 14px 14px 12px; display: flex; flex-direction: column; gap: 10px;
      transition: transform .12s ease, box-shadow .12s ease;
    }
    .month:hover { transform: translateY(-2px); box-shadow: var(--shadow); }
    .month.current { border-color: var(--sea); box-shadow: 0 0 0 3px var(--sea-soft); }
    .month.empty { opacity: .75; }
    .month-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
    .month-head h3 { margin: 0; font-size: 16px; }
    .badge {
      font-size: 11px; font-weight: 700; letter-spacing: .03em; text-transform: uppercase;
      padding: 3px 8px; border-radius: 999px; background: var(--sea); color: #fff;
    }
    .lines { display: grid; gap: 2px; }
    .line {
      display: flex; align-items: center; justify-content: space-between; gap: 8px;
      padding: 6px 8px; margin-inline: -8px; border-radius: 8px;
      font-size: 14px; cursor: pointer; border: 0; background: transparent; width: calc(100% + 16px); text-align: start;
    }
    .line:hover { background: var(--sea-soft); }
    .line .name { display: inline-flex; align-items: center; gap: 8px; color: var(--muted); }
    .line .amt { font-variant-numeric: tabular-nums; font-weight: 600; }
    .line.zero .amt { color: var(--muted); font-weight: 400; }
    .dot { width: 9px; height: 9px; border-radius: 50%; background: var(--c); flex: none; }
    .month-foot {
      border-top: 1px dashed var(--line); padding-top: 10px;
      display: grid; grid-template-columns: 1fr 1fr; gap: 8px;
    }
    .month-foot div span { display: block; font-size: 12px; color: var(--muted); }
    .month-foot div strong { font-size: 17px; font-variant-numeric: tabular-nums; }
    .month-foot .half strong { color: var(--sea); }
    .bimestre {
      font-size: 13px; padding: 7px 10px; border-radius: 10px;
      background: color-mix(in srgb, var(--sand) 70%, var(--panel)); color: #6b4f12;
      display: flex; justify-content: space-between; gap: 8px;
    }
    @media (prefers-color-scheme: dark) { .bimestre { background: #3b3220; color: #f3dca6; } }
    .empty-msg { font-size: 14px; color: var(--muted); padding: 6px 0; }

    /* ---------- Tabla ---------- */
    .table-wrap { overflow-x: auto; border: 1px solid var(--line); border-radius: 12px; }
    table { width: 100%; border-collapse: collapse; min-width: 820px; font-variant-numeric: tabular-nums; }
    th, td { padding: 11px 12px; border-bottom: 1px solid var(--line); text-align: end; white-space: nowrap; }
    th:first-child, td:first-child { text-align: start; }
    thead th { background: var(--panel-2); color: var(--muted); font-size: 12px; text-transform: uppercase; letter-spacing: .04em; position: sticky; top: 0; }
    tbody tr:last-child td { border-bottom: 0; }
    tbody tr:hover td { background: var(--sea-soft); }
    tr.current td { background: color-mix(in srgb, var(--sea-soft) 60%, transparent); }
    td.zero { color: var(--muted); }

    /* ---------- Historial ---------- */
    details.card > summary {
      list-style: none; cursor: pointer; padding: 18px 20px;
      display: flex; align-items: center; justify-content: space-between; gap: 10px;
      font-weight: 700; font-size: 18px;
    }
    details.card > summary::-webkit-details-marker { display: none; }
    details.card > summary .chev { transition: transform .2s ease; color: var(--muted); }
    details.card[open] > summary .chev { transform: rotate(180deg); }
    .filters { display: flex; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; }
    .filters input, .filters select {
      min-height: 40px; padding: 8px 12px; border-radius: 10px;
      border: 1.5px solid var(--line); background: var(--panel-2);
    }
    .filters input { flex: 1 1 220px; }
    .records { display: grid; gap: 8px; }
    .record {
      display: grid; grid-template-columns: auto 1fr auto auto; gap: 12px; align-items: center;
      padding: 10px 12px; border: 1px solid var(--line); border-radius: 12px; background: var(--panel-2);
    }
    .record .ico {
      width: 38px; height: 38px; border-radius: 10px; display: grid; place-items: center; font-size: 18px;
      background: color-mix(in srgb, var(--c) 16%, var(--panel));
    }
    .record .title { font-weight: 650; }
    .record .sub { font-size: 13px; color: var(--muted); }
    .record .amt { font-weight: 700; font-variant-numeric: tabular-nums; }
    .record .acts { display: flex; gap: 6px; }

    /* ---------- Datos inmobiliarios ---------- */
    .notes { display: grid; gap: 10px; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); }
    .note {
      border: 1px solid var(--line); border-radius: 12px; padding: 12px 14px; background: var(--panel-2);
      display: flex; justify-content: space-between; gap: 10px; align-items: flex-start;
    }
    .note span { display: block; font-size: 12px; color: var(--muted); font-weight: 600; text-transform: uppercase; letter-spacing: .03em; }
    .note strong { display: block; margin-top: 4px; font-weight: 600; overflow-wrap: anywhere; }

    /* ---------- Toasts / diálogo / carga ---------- */
    .toasts { position: fixed; inset-inline-end: 18px; bottom: 18px; display: grid; gap: 10px; z-index: 50; }
    .toast {
      background: #10202c; color: #fff; padding: 12px 16px; border-radius: 12px; box-shadow: 0 10px 30px rgba(0,0,0,.25);
      display: flex; align-items: center; gap: 10px; font-size: 14px; max-width: 360px;
      animation: pop .2s ease;
    }
    .toast.error { background: #9a2a0b; }
    @keyframes pop { from { transform: translateY(10px); opacity: 0; } to { transform: none; opacity: 1; } }
    dialog {
      border: 0; border-radius: 18px; padding: 0; max-width: 420px; width: calc(100% - 32px);
      background: var(--panel); color: var(--ink); box-shadow: 0 20px 60px rgba(0,0,0,.3);
    }
    dialog::backdrop { background: rgba(10, 25, 35, .45); backdrop-filter: blur(2px); }
    .dlg-body { padding: 22px 22px 8px; }
    .dlg-body h3 { margin: 0 0 6px; }
    .dlg-actions { display: flex; justify-content: flex-end; gap: 10px; padding: 14px 22px 20px; }
    .skeleton { height: 140px; border-radius: 14px; background: linear-gradient(90deg, var(--panel-2), var(--line), var(--panel-2)); background-size: 200% 100%; animation: shimmer 1.2s infinite; }
    @keyframes shimmer { to { background-position: -200% 0; } }
    .drop {
      border: 2px dashed var(--line); border-radius: 14px; padding: 22px; text-align: center; cursor: pointer;
      transition: border-color .15s ease, background .15s ease;
    }
    .drop.over, .drop:hover { border-color: var(--sea); background: var(--sea-soft); }
    .drop input { display: none; }
    .flash { animation: flash 1.2s ease; }
    @keyframes flash { 0% { box-shadow: 0 0 0 4px var(--c-edea); } 100% { box-shadow: none; } }

    @media (max-width: 920px) {
      .fields { grid-template-columns: 1fr 1fr; }
      .fields .wide { grid-column: span 2; }
      .fields .btn { grid-column: span 2; }
    }
    @media (max-width: 560px) {
      .hero { padding-bottom: 64px; }
      .hero-actions { width: 100%; }
      .hero-actions .btn { flex: 1; }
      .record { grid-template-columns: auto 1fr; }
      .record .amt { grid-column: 2; }
      .record .acts { grid-column: 1 / -1; justify-content: flex-end; }
      .toasts { inset-inline: 12px; }
    }
    @media print {
      .hero-actions, #formCard, #historyCard, .toolbar, .toasts { display: none !important; }
      .hero { background: none; color: #000; padding: 0 0 10px; }
      .hero::after { display: none; }
      main { margin: 0; }
      .card { box-shadow: none; }
    }
  </style>
</head>
<body>
  <header class="hero">
    <div class="hero-inner">
      <div class="brand">
        <div class="logo" aria-hidden="true">🌊</div>
        <div>
          <h1>Gastos Miramar</h1>
          <p id="todayLabel">Servicios y gastos del depto</p>
        </div>
      </div>
      <div class="hero-actions">
        <button class="btn glass" type="button" id="importBtn">⬆️ Importar Excel</button>
        <button class="btn glass" type="button" id="exportBtn">⬇️ Descargar Excel</button>
      </div>
    </div>
  </header>

  <main>
    <!-- Cargar gasto -->
    <section class="card" id="formCard">
      <div class="card-head">
        <h2>✍️ <span id="formTitle">Cargar un gasto</span></h2>
        <span class="muted" style="font-size:13px">Si ya existe ese concepto en ese mes, se actualiza.</span>
      </div>
      <div class="card-body">
        <div class="editing-banner" id="editingBanner">
          <span id="editingText"></span>
          <button class="btn sm ghost" type="button" id="cancelEdit">Cancelar</button>
        </div>
        <form id="expenseForm" autocomplete="off">
          <div class="cat-picker" id="catPicker" role="radiogroup" aria-label="Concepto"></div>
          <div class="fields">
            <label class="field">Año
              <input name="year" type="number" min="2020" max="2100" required>
            </label>
            <label class="field">Mes
              <select name="month" id="monthSelect"></select>
            </label>
            <label class="field">Importe
              <div class="money-input"><span>$</span><input name="amount" id="amountInput" type="number" min="0" step="0.01" placeholder="0" inputmode="decimal" required></div>
            </label>
            <label class="field wide">Nota
              <input name="notes" type="text" placeholder="Opcional (ej.: factura 0012, pagado con débito)">
            </label>
            <button class="btn primary" type="submit" id="saveBtn">💾 Guardar</button>
          </div>
          <div class="hint" id="splitHint">✂️ <span id="splitText"></span></div>
        </form>
      </div>
    </section>

    <!-- Resumen -->
    <section class="card" id="summaryCard">
      <div class="card-head">
        <h2>📅 Resumen del año</h2>
        <div class="toolbar">
          <div class="seg" id="yearSeg" aria-label="Año"></div>
          <div class="seg" id="viewSeg" aria-label="Vista">
            <button type="button" data-view="cards" class="active">Tarjetas</button>
            <button type="button" data-view="table">Tabla</button>
          </div>
        </div>
      </div>
      <div class="card-body">
        <div id="summary"><div class="skeleton"></div></div>
        <p class="muted" style="font-size:13px;margin:12px 0 0">Tip: tocá cualquier importe para editarlo.</p>
      </div>
    </section>

    <!-- Datos inmobiliarios -->
    <section class="card" id="notesCard">
      <div class="card-head"><h2>🏠 Datos del departamento</h2></div>
      <div class="card-body"><div class="notes" id="notes"></div></div>
    </section>

    <!-- Historial -->
    <details class="card" id="historyCard">
      <summary><span>🗂️ Historial de registros <span class="muted" id="recordCount" style="font-weight:500;font-size:14px"></span></span><span class="chev">▼</span></summary>
      <div class="card-body" style="padding-top:0">
        <div class="filters">
          <input type="search" id="search" placeholder="Buscar por concepto, mes o nota…">
          <select id="filterYear"><option value="">Todos los años</option></select>
          <select id="filterCat"><option value="">Todos los conceptos</option></select>
        </div>
        <div class="records" id="records"></div>
      </div>
    </details>
  </main>

  <!-- Importar -->
  <dialog id="importDlg">
    <form method="dialog" id="importForm">
      <div class="dlg-body">
        <h3>Importar desde Excel</h3>
        <p class="muted" style="margin-top:0">Se actualizan los importes de los meses que estén en el archivo.</p>
        <label class="drop" id="drop">
          <input type="file" id="fileInput" accept=".xlsx,.xlsm">
          <div style="font-size:30px">📄</div>
          <div id="dropText"><strong>Elegí el archivo</strong> o arrastralo acá</div>
        </label>
      </div>
      <div class="dlg-actions">
        <button class="btn ghost" value="cancel" type="submit" formnovalidate>Cancelar</button>
        <button class="btn primary" type="button" id="doImport" disabled>Importar</button>
      </div>
    </form>
  </dialog>

  <!-- Confirmar borrado -->
  <dialog id="confirmDlg">
    <div class="dlg-body">
      <h3>¿Borrar este registro?</h3>
      <p class="muted" id="confirmText" style="margin-top:0"></p>
    </div>
    <div class="dlg-actions">
      <button class="btn ghost" type="button" data-answer="no">Cancelar</button>
      <button class="btn danger" type="button" data-answer="yes">Sí, borrar</button>
    </div>
  </dialog>

  <div class="toasts" id="toasts" aria-live="polite"></div>

  <script>
    const MONTHS = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
    const SHORT = MONTHS.map(m => m.slice(0, 3));
    const CAT_INFO = {
      "EDEA":        { label: "Luz (EDEA)",     icon: "⚡", color: "var(--c-edea)" },
      "GAS":         { label: "Gas",            icon: "🔥", color: "var(--c-gas)" },
      "EXPENSAS":    { label: "Expensas",       icon: "🏢", color: "var(--c-expensas)" },
      "MGA COCHERA": { label: "Municipal cochera", icon: "🚗", color: "var(--c-cochera)" },
      "MGA DPTO":    { label: "Municipal depto",   icon: "🏠", color: "var(--c-dpto)" },
    };
    const SPLIT_CATS = ["EXPENSAS", "EDEA"];
    const info = (c) => CAT_INFO[c] || { label: c, icon: "•", color: "var(--sea)" };
    const fmt = new Intl.NumberFormat("es-AR", { style: "currency", currency: "ARS", maximumFractionDigits: 0 });
    const $ = (s) => document.querySelector(s);
    const esc = (v) => String(v ?? "").replace(/[&<>"']/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[ch]));

    const today = new Date();
    const state = { data: null, year: today.getFullYear(), view: localStorage.getItem("miramar.view") || "cards", editingId: null };

    /* ---------- utilidades ---------- */
    function toast(msg, type = "ok") {
      const el = document.createElement("div");
      el.className = `toast ${type}`;
      el.innerHTML = `<span>${type === "error" ? "⚠️" : "✅"}</span><span>${esc(msg)}</span>`;
      $("#toasts").appendChild(el);
      setTimeout(() => el.remove(), 3800);
    }
    async function api(path, options) {
      const res = await fetch(path, options);
      const body = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(body.error || "No se pudo completar la operación");
      return body;
    }
    function confirmBox(text) {
      return new Promise(resolve => {
        const dlg = $("#confirmDlg");
        $("#confirmText").textContent = text;
        const onClick = (e) => {
          const b = e.target.closest("[data-answer]"); if (!b) return;
          dlg.removeEventListener("click", onClick); dlg.close(); resolve(b.dataset.answer === "yes");
        };
        dlg.addEventListener("click", onClick);
        dlg.addEventListener("cancel", () => { dlg.removeEventListener("click", onClick); resolve(false); }, { once: true });
        dlg.showModal();
      });
    }
    function nextMonth(y, m) { return m === 12 ? [y + 1, 1] : [y, m + 1]; }

    /* ---------- formulario ---------- */
    function setupForm(categories) {
      if (!$("#catPicker").children.length) {
        $("#catPicker").innerHTML = categories.map((c, i) => `
          <input type="radio" name="category" id="cat${i}" value="${esc(c)}" ${i === 0 ? "checked" : ""}>
          <label for="cat${i}" style="--c:${info(c).color}"><span>${info(c).icon}</span>${esc(info(c).label)}</label>
        `).join("");
        $("#monthSelect").innerHTML = MONTHS.map((m, i) => `<option value="${i + 1}">${m}</option>`).join("");
        $("#monthSelect").value = String(today.getMonth() + 1);
        $('[name="year"]').value = today.getFullYear();
      }
      updateHint();
    }
    function formValues() {
      const f = $("#expenseForm");
      return {
        year: Number(f.year.value), month: Number(f.month.value),
        category: (f.querySelector('[name="category"]:checked') || {}).value,
        amount: Number(f.amount.value || 0), notes: f.notes.value,
      };
    }
    function updateHint() {
      const v = formValues();
      const show = SPLIT_CATS.includes(v.category) && !state.editingId;
      $("#splitHint").classList.toggle("show", show);
      if (show) {
        const [ny, nm] = nextMonth(v.year, v.month);
        const half = v.amount ? fmt.format(v.amount / 2) : "la mitad";
        $("#splitText").innerHTML = `${esc(info(v.category).label)} se reparte en dos meses: <strong>${half}</strong> en ${MONTHS[v.month - 1]} ${v.year} y <strong>${half}</strong> en ${MONTHS[nm - 1]} ${ny}.`;
      }
    }
    function startEdit(year, month, category) {
      const rec = state.data.expenses.find(r => r.year === year && r.month === month && r.category === category);
      const f = $("#expenseForm");
      f.year.value = year; f.month.value = month;
      const radio = [...f.querySelectorAll('[name="category"]')].find(r => r.value === category);
      if (radio) radio.checked = true;
      f.amount.value = rec ? rec.amount : "";
      f.notes.value = rec ? (rec.notes || "") : "";
      state.editingId = rec ? rec.id : null;
      $("#formTitle").textContent = rec ? "Editar gasto" : "Cargar un gasto";
      $("#editingBanner").classList.toggle("show", !!rec);
      $("#editingText").innerHTML = rec ? `Editando <strong>${esc(info(category).label)}</strong> de ${MONTHS[month - 1]} ${year}. El importe se guarda tal cual, sin dividir.` : "";
      updateHint();
      $("#formCard").scrollIntoView({ behavior: "smooth", block: "start" });
      $("#formCard").classList.remove("flash"); void $("#formCard").offsetWidth; $("#formCard").classList.add("flash");
      setTimeout(() => f.amount.focus({ preventScroll: true }), 350);
    }
    function stopEdit() {
      state.editingId = null;
      $("#formTitle").textContent = "Cargar un gasto";
      $("#editingBanner").classList.remove("show");
      $("#expenseForm").amount.value = ""; $("#expenseForm").notes.value = "";
      updateHint();
    }

    /* ---------- resumen ---------- */
    function monthMap(year) {
      const map = {};
      for (const m of state.data.months) if (m.year === year) map[m.month] = m;
      return map;
    }
    function renderYears() {
      const years = new Set(state.data.years); years.add(today.getFullYear());
      const list = [...years].sort((a, b) => a - b);
      if (!list.includes(state.year)) state.year = list[list.length - 1];
      $("#yearSeg").innerHTML = list.map(y => `<button type="button" data-year="${y}" class="${y === state.year ? "active" : ""}">${y}</button>`).join("");
      $("#filterYear").innerHTML = `<option value="">Todos los años</option>` + [...list].reverse().map(y => `<option>${y}</option>`).join("");
    }
    function renderSummary() {
      const cats = state.data.categories;
      const map = monthMap(state.year);
      const isNow = (m) => state.year === today.getFullYear() && m === today.getMonth() + 1;
      document.querySelectorAll("#viewSeg button").forEach(b => b.classList.toggle("active", b.dataset.view === state.view));

      if (state.view === "table") {
        const rows = MONTHS.map((name, i) => {
          const m = map[i + 1];
          const cells = cats.map(c => {
            const v = m ? m.categories[c] || 0 : 0;
            return `<td class="${v ? "" : "zero"}"><button class="line ${v ? "" : "zero"}" style="width:auto;margin:0;padding:2px 6px;display:inline" data-edit="${i + 1}|${esc(c)}"><span class="amt">${v ? fmt.format(v) : "—"}</span></button></td>`;
          }).join("");
          const bim = (i % 2 === 1) ? (((map[i] || {}).half || 0) + ((m || {}).half || 0)) : null;
          return `<tr class="${isNow(i + 1) ? "current" : ""}"><td><strong>${name}</strong></td>${cells}
            <td><strong>${m ? fmt.format(m.total) : "—"}</strong></td>
            <td style="color:var(--sea);font-weight:700">${m ? fmt.format(m.half) : "—"}</td>
            <td class="muted">${bim !== null && bim ? fmt.format(bim) : ""}</td></tr>`;
        }).join("");
        $("#summary").innerHTML = `<div class="table-wrap"><table>
          <thead><tr><th>Mes</th>${cats.map(c => `<th>${info(c).icon} ${esc(info(c).label)}</th>`).join("")}<th>Total</th><th>Mitad</th><th>Total 2 meses</th></tr></thead>
          <tbody>${rows}</tbody></table></div>`;
        return;
      }

      $("#summary").innerHTML = `<div class="months">${MONTHS.map((name, i) => {
        const mNum = i + 1, m = map[mNum];
        const lines = m ? cats.map(c => {
          const v = m.categories[c] || 0;
          return `<button type="button" class="line ${v ? "" : "zero"}" data-edit="${mNum}|${esc(c)}" title="Editar ${esc(info(c).label)}">
            <span class="name"><span class="dot" style="--c:${info(c).color}"></span>${esc(info(c).label)}</span>
            <span class="amt">${v ? fmt.format(v) : "—"}</span></button>`;
        }).join("") : `<div class="empty-msg">Sin gastos cargados.</div>
          <button type="button" class="btn sm" data-add="${mNum}">＋ Agregar gasto</button>`;
        const bim = (mNum % 2 === 0 && (map[mNum - 1] || m))
          ? `<div class="bimestre"><span>Bimestre ${SHORT[i - 1]}–${SHORT[i]}</span><strong>${fmt.format(((map[mNum - 1] || {}).half || 0) + ((m || {}).half || 0))}</strong></div>` : "";
        return `<article class="month ${isNow(mNum) ? "current" : ""} ${m ? "" : "empty"}">
          <div class="month-head"><h3>${name}</h3>${isNow(mNum) ? '<span class="badge">Este mes</span>' : ""}</div>
          <div class="lines">${lines}</div>
          ${m ? `<div class="month-foot"><div><span>Total</span><strong>${fmt.format(m.total)}</strong></div>
                 <div class="half"><span>Mitad (/2)</span><strong>${fmt.format(m.half)}</strong></div></div>` : ""}
          ${bim}
        </article>`;
      }).join("")}</div>`;
    }

    /* ---------- historial ---------- */
    function renderRecords() {
      const q = $("#search").value.trim().toLowerCase();
      const fy = $("#filterYear").value, fc = $("#filterCat").value;
      const list = state.data.expenses
        .filter(r => (!fy || String(r.year) === fy) && (!fc || r.category === fc))
        .filter(r => !q || `${r.category} ${info(r.category).label} ${r.month_name} ${r.year} ${r.notes}`.toLowerCase().includes(q))
        .sort((a, b) => (b.year - a.year) || (b.month - a.month));
      $("#recordCount").textContent = `(${state.data.expenses.length})`;
      $("#records").innerHTML = list.map(r => `
        <div class="record" style="--c:${info(r.category).color}">
          <div class="ico">${info(r.category).icon}</div>
          <div>
            <div class="title">${esc(info(r.category).label)} · ${esc(r.month_name)} ${r.year}</div>
            <div class="sub">${r.notes ? esc(r.notes) + " · " : ""}Actualizado ${esc(new Date(r.updated_at).toLocaleString("es-AR", { dateStyle: "short", timeStyle: "short" }))}</div>
          </div>
          <div class="amt">${fmt.format(r.amount)}</div>
          <div class="acts">
            <button class="btn icon ghost" type="button" title="Editar" data-edit-id="${r.id}">✏️</button>
            <button class="btn icon danger" type="button" title="Borrar" data-delete="${r.id}">🗑️</button>
          </div>
        </div>`).join("") || `<div class="empty-msg">No hay registros que coincidan.</div>`;
    }

    /* ---------- datos inmobiliarios ---------- */
    function renderNotes() {
      const notes = state.data.notes;
      $("#notesCard").style.display = notes.length ? "" : "none";
      $("#notes").innerHTML = notes.map(n => `
        <div class="note">
          <div><span>${esc(n.label)}</span><strong>${esc(n.value || "—")}</strong></div>
          ${n.value ? `<button class="btn icon ghost" type="button" title="Copiar" data-copy="${esc(n.value)}">📋</button>` : ""}
        </div>`).join("");
    }

    async function load() {
      state.data = await api("/api/data");
      setupForm(state.data.categories);
      if (!$("#filterCat").dataset.ready) {
        $("#filterCat").innerHTML += state.data.categories.map(c => `<option value="${esc(c)}">${esc(info(c).label)}</option>`).join("");
        $("#filterCat").dataset.ready = "1";
      }
      renderYears(); renderSummary(); renderRecords(); renderNotes();
    }

    /* ---------- eventos ---------- */
    $("#todayLabel").textContent = `Servicios y gastos del depto · ${today.toLocaleDateString("es-AR", { weekday: "long", day: "numeric", month: "long" })}`;
    $("#expenseForm").addEventListener("input", updateHint);
    $("#expenseForm").addEventListener("change", updateHint);
    $("#cancelEdit").addEventListener("click", stopEdit);

    $("#expenseForm").addEventListener("submit", async (e) => {
      e.preventDefault();
      const v = formValues();
      if (!v.category) return toast("Elegí un concepto", "error");
      const btn = $("#saveBtn"); btn.disabled = true;
      try {
        const res = state.editingId
          ? await api("/api/expense/update", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ...v, id: state.editingId }) })
          : await api("/api/expense", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(v) });
        toast(state.editingId ? "Gasto actualizado" : (res.split ? "Gasto guardado y dividido en dos meses" : "Gasto guardado"));
        state.year = v.year;
        stopEdit();
        await load();
      } catch (err) { toast(err.message, "error"); }
      finally { btn.disabled = false; }
    });

    $("#yearSeg").addEventListener("click", (e) => {
      const b = e.target.closest("[data-year]"); if (!b) return;
      state.year = Number(b.dataset.year); renderYears(); renderSummary();
    });
    $("#viewSeg").addEventListener("click", (e) => {
      const b = e.target.closest("[data-view]"); if (!b) return;
      state.view = b.dataset.view; localStorage.setItem("miramar.view", state.view); renderSummary();
    });
    $("#summary").addEventListener("click", (e) => {
      const ed = e.target.closest("[data-edit]");
      if (ed) { const [m, c] = ed.dataset.edit.split("|"); return startEdit(state.year, Number(m), c); }
      const add = e.target.closest("[data-add]");
      if (add) {
        stopEdit();
        const f = $("#expenseForm"); f.year.value = state.year; f.month.value = add.dataset.add; updateHint();
        $("#formCard").scrollIntoView({ behavior: "smooth" }); setTimeout(() => f.amount.focus({ preventScroll: true }), 350);
      }
    });

    ["input", "change"].forEach(ev => ["#search", "#filterYear", "#filterCat"].forEach(s => $(s).addEventListener(ev, renderRecords)));
    $("#records").addEventListener("click", async (e) => {
      const ed = e.target.closest("[data-edit-id]");
      if (ed) { const r = state.data.expenses.find(x => x.id === Number(ed.dataset.editId)); if (r) startEdit(r.year, r.month, r.category); return; }
      const del = e.target.closest("[data-delete]"); if (!del) return;
      const r = state.data.expenses.find(x => x.id === Number(del.dataset.delete));
      const ok = await confirmBox(r ? `${info(r.category).label} de ${r.month_name} ${r.year} por ${fmt.format(r.amount)}.` : "");
      if (!ok) return;
      try { await api(`/api/expense?id=${del.dataset.delete}`, { method: "DELETE" }); toast("Registro borrado"); await load(); }
      catch (err) { toast(err.message, "error"); }
    });
    $("#notes").addEventListener("click", async (e) => {
      const b = e.target.closest("[data-copy]"); if (!b) return;
      try { await navigator.clipboard.writeText(b.dataset.copy); toast("Copiado al portapapeles"); }
      catch { toast("No se pudo copiar", "error"); }
    });

    /* importar */
    const fileInput = $("#fileInput");
    $("#importBtn").addEventListener("click", () => { fileInput.value = ""; $("#dropText").innerHTML = "<strong>Elegí el archivo</strong> o arrastralo acá"; $("#doImport").disabled = true; $("#importDlg").showModal(); });
    fileInput.addEventListener("change", () => {
      const f = fileInput.files[0];
      $("#dropText").innerHTML = f ? `📎 <strong>${esc(f.name)}</strong>` : "<strong>Elegí el archivo</strong> o arrastralo acá";
      $("#doImport").disabled = !f;
    });
    const drop = $("#drop");
    ["dragenter", "dragover"].forEach(ev => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
    ["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
    drop.addEventListener("drop", (e) => { if (e.dataTransfer.files.length) { fileInput.files = e.dataTransfer.files; fileInput.dispatchEvent(new Event("change")); } });
    $("#doImport").addEventListener("click", async () => {
      const f = fileInput.files[0]; if (!f) return;
      const btn = $("#doImport"); btn.disabled = true; btn.textContent = "Importando…";
      try {
        const fd = new FormData(); fd.append("file", f);
        const body = await api("/api/import", { method: "POST", body: fd });
        $("#importDlg").close();
        toast(`Excel importado: ${body.expenses} importes y ${body.notes} datos del depto`);
        await load();
      } catch (err) { toast(err.message, "error"); }
      finally { btn.disabled = false; btn.textContent = "Importar"; }
    });

    /* exportar */
    $("#exportBtn").addEventListener("click", () => { window.location.href = "/api/export.xlsx"; toast("Descargando Excel…"); });

    load().catch(err => { $("#summary").innerHTML = `<div class="empty-msg">No se pudieron cargar los datos: ${esc(err.message)}</div>`; });
  </script>
</body>
</html>"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt: str, *args: Any) -> None:
        print(f"{self.address_string()} - {fmt % args}")

    def send_json(self, payload: Any, status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_error_json(self, exc: Exception, status: int = 400) -> None:
        self.send_json({"error": str(exc)}, status)

    def read_json(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8") or "{}")

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/":
                body = INDEX_HTML.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif parsed.path == "/api/data":
                self.send_json(get_dashboard())
            elif parsed.path == "/api/export.xlsx":
                data = export_xlsx_bytes()
                name = f"miramar_gastos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{name}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            elif parsed.path.startswith("/exports/"):
                target = (EXPORT_DIR / Path(parsed.path).name).resolve()
                if not str(target).startswith(str(EXPORT_DIR.resolve())) or not target.exists():
                    raise FileNotFoundError("Archivo no encontrado")
                data = target.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{target.name}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            else:
                self.send_json({"error": "No encontrado"}, 404)
        except Exception as exc:
            self.send_error_json(exc, 500)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/expense":
                self.send_json(upsert_expense(self.read_json()))
            elif parsed.path == "/api/expense/update":
                self.send_json(update_expense(self.read_json()))
            elif parsed.path == "/api/import":
                length = int(self.headers.get("Content-Length", "0"))
                uploaded = parse_multipart_file(self.headers, self.rfile.read(length))
                if uploaded is None:
                    raise ValueError("Elegí un archivo Excel para cargar")
                filename, content = uploaded
                try:
                    self.send_json(import_workbook(content, filename))
                except zipfile.BadZipFile as exc:
                    raise ValueError("El archivo no es un Excel válido (.xlsx).") from exc
                except (KeyError, ValueError, OSError) as exc:
                    raise ValueError(f"No se pudo leer el Excel ({exc}). Revisá que tenga el formato de la planilla Miramar.") from exc
            elif parsed.path == "/api/export":
                out = export_xlsx()
                self.send_json({"url": f"/exports/{out.name}"})
            else:
                self.send_json({"error": "No encontrado"}, 404)
        except Exception as exc:
            self.send_error_json(exc, 400)

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        try:
            if parsed.path == "/api/expense":
                params = parse_qs(parsed.query)
                self.send_json(delete_expense(int(params.get("id", ["0"])[0])))
            else:
                self.send_json({"error": "No encontrado"}, 404)
        except Exception as exc:
            self.send_error_json(exc, 400)


def main() -> None:
    init_db()
    seed_default_if_empty()
    host = os.environ.get("MIRAMAR_HOST", "127.0.0.1")
    port = int(os.environ.get("MIRAMAR_PORT", "8765"))
    httpd = ThreadingHTTPServer((host, port), Handler)
    print(f"Miramar app lista en http://{host}:{port}")
    print(f"Base SQLite: {DB_PATH}")
    httpd.serve_forever()


if __name__ == "__main__":
    main()
