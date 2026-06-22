import pandas as pd
import datetime
from sqlalchemy import text
from sqlalchemy.engine import Engine
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from io import BytesIO
from fastapi import HTTPException


# ── Helper: fetch title from reports table ────────────────────────────────────
def get_title(engine: Engine, table_name: str) -> str:
    try:
        with engine.connect() as conn:
            result = conn.execute(
                text("SELECT title FROM reports WHERE table_name = :t"),
                {"t": table_name}
            )
            row = result.fetchone()
            return row[0] if row else table_name
    except Exception:
        return table_name


# ── Helper: fetch all table names (exclude reports table) ─────────────────────
def get_all_tables(engine: Engine) -> list[str]:
    with engine.connect() as conn:
        result = conn.execute(text("""
            SELECT table_name
            FROM information_schema.tables
            WHERE table_schema = 'public'
              AND table_type = 'BASE TABLE'
              AND table_name != 'reports'
            ORDER BY table_name;
        """))
        return [row[0] for row in result]


# ── Helper: fetch table data as DataFrame ─────────────────────────────────────
def fetch_table(engine: Engine, table_name: str) -> pd.DataFrame:
    with engine.connect() as conn:
        df = pd.read_sql(text(f'SELECT * FROM "{table_name}"'), conn)
        if 'id' in df.columns:
            df = df.drop(columns=['id'])
        return df


# ── Helper: safely convert a cell value ───────────────────────────────────────
def convert_val(val):
    if val is None:
        return None
    if hasattr(val, 'item'):
        val = val.item()
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, datetime.date):
        return val.strftime("%d-%m-%Y")
    if isinstance(val, datetime.time):
        return val.strftime("%H:%M:%S")
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        try:
            if pd.isna(val):
                return None
        except Exception:
            pass
        return val
    s = str(val)
    if s in ('nan', 'None', 'NaT', 'NaN'):
        return None
    # ✅ Convert numeric strings to actual numbers
    try:
        if '.' in s:
            return float(s)
        return int(s)
    except (ValueError, TypeError):
        pass
    return s


# ── Helper: convert DataFrame → Univer-compatible sheet dict ─────────────────
def df_to_univer_sheet(df: pd.DataFrame, sheet_name: str, title: str) -> dict:
    cell_data = {}
    column_widths = {}
    col_count = len(df.columns)

    # ── Row 0: Merged Title ───────────────────────────────────────────────────
    cell_data[0] = {
        0: {
            "v": title,
            "t": "s",
            "s": {
                "bl": 1,
                "ht": 2,
                "vt": 2,
                "fs": 12,
                "bg": "FFFFFF"
            }
        }
    }

    # ── Row 1: Headers ────────────────────────────────────────────────────────
    cell_data[1] = {}
    for col_idx, col_name in enumerate(df.columns):
        cell_data[1][col_idx] = {
            "v": str(col_name),
            "t": "s",
            "s": {"bl": 1, "bg": "FFD9E1F2", "ht": 2, "vt": 2}
        }
        max_len = len(str(col_name))
        for raw in df[col_name]:
            v = convert_val(raw)
            if v is not None:
                max_len = max(max_len, len(str(v)))
        column_widths[col_idx] = min(max_len * 9 + 16, 300)

    # ── Row 2+: Data ──────────────────────────────────────────────────────────
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        cell_data[row_idx] = {}
        for col_idx, col_name in enumerate(df.columns):
            v = convert_val(row[col_name])
            if v is None:
                continue
            if isinstance(v, bool):
                cell_data[row_idx][col_idx] = {"v": v, "t": "b"}
            elif isinstance(v, (int, float)):
                cell_data[row_idx][col_idx] = {"v": v, "t": "n"}
            else:
                cell_data[row_idx][col_idx] = {"v": v, "t": "s"}

    return {
        "name": sheet_name,
        "cellData": cell_data,
        "rowCount": len(df) + 2 + 1000,
        "columnCount": max(col_count, 1000),
        "columnWidths": column_widths,
        "rowHeights": {},
        "merges": [
            {
                "startRow": 0,
                "endRow": 0,
                "startColumn": 0,
                "endColumn": col_count - 1
            }
        ],
    }


# ── Helper: build workbook JSON ───────────────────────────────────────────────
def build_workbook_json(engine: Engine) -> dict:
    tables = get_all_tables(engine)
    if not tables:
        raise HTTPException(status_code=404, detail="No tables found.")
    sheets = []
    for table in tables:
        df = fetch_table(engine, table)
        title = get_title(engine, table)
        sheets.append(df_to_univer_sheet(df, table, title))
    return {"sheets": sheets, "activeSheet": 0}


# ── Helper: build .xlsx bytes ─────────────────────────────────────────────────
def build_xlsx_bytes(engine: Engine) -> bytes:
    
    tables = get_all_tables(engine)
    if not tables:
        raise HTTPException(status_code=404, detail="No tables found.")

    wb = Workbook()
    wb.remove(wb.active)  # remove default empty sheet

    for table in tables:
        df = fetch_table(engine, table)
        title = get_title(engine, table)
        sheet_name = table[:31]
        col_count = len(df.columns)

        ws = wb.create_sheet(title=sheet_name)

        # ── Row 1: Merged title ───────────────────────────────────────────────
        ws.cell(row=1, column=1).value = title
        ws.cell(row=1, column=1).font = Font(bold=True, size=12)
        ws.cell(row=1, column=1).alignment = Alignment(
            horizontal="center", vertical="center"
        )
        if col_count > 1:
            ws.merge_cells(
                start_row=1, start_column=1,
                end_row=1, end_column=col_count
            )
        ws.row_dimensions[1].height = 25

        # ── Row 2: Headers ────────────────────────────────────────────────────
        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=2, column=col_idx)
            cell.value = col_name
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9E1F2")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        # ── Row 3+: Data using convert_val for correct types ──────────────────
        for row_idx, (_, row) in enumerate(df.iterrows(), start=3):
            for col_idx, col_name in enumerate(df.columns, start=1):
                v = convert_val(row[col_name])
                if v is not None:
                    ws.cell(row=row_idx, column=col_idx).value = v

        # ── Auto column widths ────────────────────────────────────────────────
        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = len(str(col_name))
            for raw in df[col_name]:
                v = convert_val(raw)
                if v is not None:
                    max_len = max(max_len, len(str(v)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 50)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.read();
