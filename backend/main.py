from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
import pandas as pd
from sqlalchemy import create_engine, text
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import os
import datetime
from dotenv import load_dotenv

load_dotenv()

app = FastAPI()

FILES_DIR = os.path.join(os.path.dirname(__file__), "files")
os.makedirs(FILES_DIR, exist_ok=True)

app.mount("/files", StaticFiles(directory=FILES_DIR), name="report")

origins = os.getenv("ALLOWED_ORIGINS", "*").split(",")
app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

DB_HOST     = os.getenv("DB_HOST")
DB_PORT     = os.getenv("DB_PORT")
DB_NAME     = os.getenv("DB_NAME")
DB_USER     = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")

DATABASE_URL = f"postgresql+psycopg2://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}"

def get_engine():
    return create_engine(DATABASE_URL)


def get_title(engine, table_name: str) -> str:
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


def get_all_tables(engine) -> list[str]:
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


def fetch_table(engine, table_name: str, date_filter: str = None) -> pd.DataFrame:
    with engine.connect() as conn:
        col_result = conn.execute(text("""
            SELECT column_name FROM information_schema.columns
            WHERE table_name = :t AND column_name = 'date'
        """), {"t": table_name})
        has_date_col = col_result.fetchone() is not None

        if date_filter and has_date_col:
            df = pd.read_sql(
                text(f'SELECT * FROM "{table_name}" WHERE date = :date'),
                conn,
                params={"date": date_filter}
            )
        else:
            df = pd.read_sql(text(f'SELECT * FROM "{table_name}"'), conn)

        if 'id' in df.columns:
            df = df.drop(columns=['id'])
        return df


def write_cell(ws, row_idx, col_idx, col_name, val):
    cell = ws.cell(row=row_idx, column=col_idx)

    if val is None:
        return

    if hasattr(val, 'item'):
        val = val.item()

    # ── datetime ──────────────────────────────────────────
    if isinstance(val, datetime.datetime):
        cell.value = val
        cell.number_format = 'DD-MM-YYYY HH:MM:SS'
        return

    # ── date ──────────────────────────────────────────────
    if isinstance(val, datetime.date):
        cell.value = val.strftime("%Y-%m-%d")
        cell.number_format = '@'
        return

    # ── time ──────────────────────────────────────────────
    if isinstance(val, datetime.time):
        cell.value = val.strftime("%H:%M:%S")
        cell.number_format = '@'
        return

    # ── bool ──────────────────────────────────────────────
    if isinstance(val, bool):
        cell.value = val
        return

    # ── int / float ───────────────────────────────────────
    if isinstance(val, (int, float)):
        try:
            if pd.isna(val):
                return
        except Exception:
            pass

        # duration column: integer minutes → HH:MM:SS string
        if col_name == 'duration':
            total_seconds = int(val) * 60
            h = total_seconds // 3600
            m = (total_seconds % 3600) // 60
            s = total_seconds % 60
            cell.value = f"{h:02}:{m:02}:{s:02}"
            cell.number_format = '@'
            return

        # Always store as integer if it is whole number
        if isinstance(val, float) and val == int(val):
            cell.value = int(val)
            cell.number_format = '0'
        elif isinstance(val, int):
            cell.value = val
            cell.number_format = '0'
        else:
            cell.value = val
            cell.number_format = '0.00'
        return

    # ── string ────────────────────────────────────────────
    s = str(val)
    if s in ('nan', 'None', 'NaT', 'NaN', ''):
        return

    # duration string "00:30:00" → keep as string
    if col_name == 'duration' and ':' in s:
        cell.value = s
        cell.number_format = '@'
        return

    # time string "09:30:00" → keep as string
    if ':' in s and len(s) == 8:
        cell.value = s
        cell.number_format = '@'
        return

    # numeric string → convert to number
    try:
        if '.' in s:
            f = float(s)
            if f == int(f):
                cell.value = int(f)
                cell.number_format = '0'
            else:
                cell.value = f
                cell.number_format = '0.00'
        else:
            cell.value = int(s)
            cell.number_format = '0'
        return
    except (ValueError, TypeError):
        pass

    cell.value = s

def generate_excel(engine, date_filter: str = None) -> str:
    tables = get_all_tables(engine)
    if not tables:
        raise HTTPException(status_code=404, detail="No tables found.")

    wb = Workbook()
    wb.remove(wb.active)

    for table in tables:
        df = fetch_table(engine, table, date_filter)
        title = get_title(engine, table)
        sheet_name = table[:31]
        ws = wb.create_sheet(title=sheet_name)

        col_count = len(df.columns)

        # ── Title row ──────────────────────────────────────
        # ── Title row ──────────────────────────────────────────
        title_cell = ws.cell(row=1, column=1)
        title_cell.value = title
        title_cell.font = Font(bold=True, size=12)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=col_count)
        ws.row_dimensions[1].height = 25

        # ── Header row ─────────────────────────────────────
        header_fill = PatternFill("solid", fgColor="D9E1F2")
        header_font = Font(bold=True)
        header_align = Alignment(horizontal="center", vertical="center")

        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=2, column=col_idx)
            cell.value = col_name
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
        ws.row_dimensions[2].height = 20

        # ── Data rows ──────────────────────────────────────
        for row_idx, (_, row) in enumerate(df.iterrows(), start=3):
            for col_idx, col_name in enumerate(df.columns, start=1):
                write_cell(ws, row_idx, col_idx, col_name, row[col_name])

        # ── Auto column widths ─────────────────────────────
        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = len(str(col_name))
            for val in df[col_name]:
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

    date_str = date_filter or datetime.date.today().strftime("%Y-%m-%d")
    file_name = f"report_{date_str}.xlsx"
    file_path = os.path.join(FILES_DIR, file_name)
    wb.save(file_path)
    return file_name


@app.get("/api/export/generate")
def export_generate(date: str = None):
    try:
        engine = get_engine()
        file_name = generate_excel(engine, date)
        file_url = f"http://localhost:8000/files/{file_name}"
        return {"fileUrl": file_url, "fileName": file_name}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/api/export/download")
def export_download(date: str = None):
    try:
        engine = get_engine()
        file_name = generate_excel(engine, date)
        file_path = os.path.join(FILES_DIR, file_name)
        return FileResponse(
            path=file_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=file_name
        )
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/health")
def health():
    return {"status": "ok"}