"""
Smart BOM — Backend API
axralov.uz | Procurement Tools
"""

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
import pandas as pd
import numpy as np
from thefuzz import fuzz, process
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
import io
import re
import json
from typing import List, Optional

app = FastAPI(title="Smart BOM API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ─────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────
MATCH_THRESHOLD = 75  # Minimum fuzzy match score (%)

NAME_KEYWORDS = [
    "наименован",
    "товар",
    "описан",
    "номенклатур",
    "name",
    "item",
    "product",
    "description",
    "артикул",
    "позиц",
]
QTY_KEYWORDS = ["кол", "qty", "штук", "объем", "количеств", "quantity", "шт"]
PRICE_KEYWORDS = [
    "цен",
    "стоимост",
    "price",
    "сум",
    "usd",
    "eur",
    "тариф",
    "прайс",
    "sum",
]


# ─────────────────────────────────────────────────────────
# HELPER: normalize text
# ─────────────────────────────────────────────────────────
def normalize(text: str) -> str:
    if not isinstance(text, str):
        text = str(text) if pd.notna(text) else ""
    text = text.lower()
    text = re.sub(r"[\"'()\[\]{}<>«»,;:!?@#$%^&*+=|\\/_]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def col_contains_keyword(col_name: str, keywords: list) -> bool:
    col_norm = normalize(col_name)
    return any(kw in col_norm for kw in keywords)


# ─────────────────────────────────────────────────────────
# HELPER: load file to DataFrame (auto-detect header row)
# ─────────────────────────────────────────────────────────
def load_file(file_bytes: bytes, filename: str) -> pd.DataFrame:
    ext = filename.rsplit(".", 1)[-1].lower()
    try:
        if ext in ("xlsx", "xls"):
            # Try to find header row in first 20 rows
            raw = pd.read_excel(io.BytesIO(file_bytes), header=None, nrows=30)
            header_row = find_header_row(raw)
            df = pd.read_excel(io.BytesIO(file_bytes), header=header_row)
        elif ext == "csv":
            raw = pd.read_csv(
                io.BytesIO(file_bytes),
                header=None,
                nrows=30,
                encoding="utf-8-sig",
                sep=None,
                engine="python",
            )
            header_row = find_header_row(raw)
            df = pd.read_csv(
                io.BytesIO(file_bytes),
                header=header_row,
                encoding="utf-8-sig",
                sep=None,
                engine="python",
            )
        else:
            raise ValueError(f"Unsupported file format: {ext}")
    except Exception as e:
        raise HTTPException(
            status_code=400, detail=f"Ошибка чтения файла '{filename}': {str(e)}"
        )

    # Clean up column names
    df.columns = [str(c).strip() for c in df.columns]
    # Drop fully empty rows/cols
    df = df.dropna(how="all").reset_index(drop=True)
    return df


def find_header_row(raw: pd.DataFrame) -> int:
    """Find the row index that looks like a header (contains known keywords)."""
    all_keywords = NAME_KEYWORDS + QTY_KEYWORDS + PRICE_KEYWORDS
    best_row = 0
    best_score = 0
    for i in range(min(20, len(raw))):
        row_vals = [normalize(str(v)) for v in raw.iloc[i] if pd.notna(v)]
        score = sum(1 for val in row_vals for kw in all_keywords if kw in val)
        if score > best_score:
            best_score = score
            best_row = i
    return best_row


# ─────────────────────────────────────────────────────────
# HELPER: auto-detect columns
# ─────────────────────────────────────────────────────────
def find_name_col(df: pd.DataFrame) -> Optional[str]:
    # 1. Check column names
    for col in df.columns:
        if col_contains_keyword(col, NAME_KEYWORDS):
            return col
    # 2. Fallback: text column with longest average string length
    text_cols = df.select_dtypes(include=["object"]).columns.tolist()
    if not text_cols:
        return None
    avg_lens = {
        col: df[col].dropna().astype(str).apply(len).mean() for col in text_cols
    }
    return max(avg_lens, key=avg_lens.get) if avg_lens else None


def find_qty_col(df: pd.DataFrame) -> Optional[str]:
    for col in df.columns:
        if col_contains_keyword(col, QTY_KEYWORDS):
            return col
    return None


def find_price_col(df: pd.DataFrame, name_col: str) -> Optional[str]:
    # 1. Check column names
    for col in df.columns:
        if col_contains_keyword(col, PRICE_KEYWORDS):
            return col
    # 2. Fallback: first numeric column to the RIGHT of name_col
    if name_col and name_col in df.columns:
        name_idx = df.columns.tolist().index(name_col)
        for col in df.columns[name_idx + 1 :]:
            if pd.to_numeric(df[col], errors="coerce").notna().sum() > len(df) * 0.4:
                return col
    # 3. Any numeric column
    for col in df.columns:
        if pd.to_numeric(df[col], errors="coerce").notna().sum() > len(df) * 0.4:
            return col
    return None


# ─────────────────────────────────────────────────────────
# CORE: parse supplier file → {normalized_name: price}
# ─────────────────────────────────────────────────────────
def parse_supplier(file_bytes: bytes, filename: str) -> tuple[dict, str, str]:
    df = load_file(file_bytes, filename)
    name_col = find_name_col(df)
    price_col = find_price_col(df, name_col)

    if not name_col:
        raise HTTPException(
            400, detail=f"Не найдена колонка 'Наименование' в файле '{filename}'"
        )
    if not price_col:
        raise HTTPException(
            400, detail=f"Не найдена колонка 'Цена' в файле '{filename}'"
        )

    mapping = {}
    for _, row in df.iterrows():
        raw_name = str(row[name_col]) if pd.notna(row[name_col]) else ""
        raw_price = row[price_col]
        if not raw_name or raw_name in ("nan", ""):
            continue
        try:
            price = float(str(raw_price).replace(" ", "").replace(",", "."))
        except:
            continue
        if price <= 0:
            continue
        mapping[normalize(raw_name)] = price

    return mapping, name_col, price_col


# ─────────────────────────────────────────────────────────
# CORE: fuzzy match
# ─────────────────────────────────────────────────────────
def match_price(query: str, supplier_map: dict) -> Optional[float]:
    if not supplier_map:
        return None
    query_norm = normalize(query)
    candidates = list(supplier_map.keys())
    result = process.extractOne(
        query_norm,
        candidates,
        scorer=fuzz.token_set_ratio,
        score_cutoff=MATCH_THRESHOLD,
    )
    if result:
        return supplier_map[result[0]]
    return None


# ─────────────────────────────────────────────────────────
# EXCEL REPORT GENERATION
# ─────────────────────────────────────────────────────────
PURPLE = "FF6D28D9"
GREEN_WIN = "FFdcfce7"
GREEN_DARK = "FF16A34A"
GRAY_BG = "FFF9FAFB"
WHITE = "FFFFFFFF"
HEADER_GREEN = "FF166534"


def make_border(style="thin"):
    s = Side(style=style, color="FFE5E7EB")
    return Border(left=s, right=s, top=s, bottom=s)


def make_fill(hex_color: str):
    return PatternFill("solid", fgColor=hex_color)


def header_font(size=10, color="FFFFFFFF", bold=True):
    return Font(name="Calibri", bold=bold, size=size, color=color)


def cell_font(size=10, bold=False, color="FF111827"):
    return Font(name="Calibri", bold=bold, size=size, color=color)


def generate_excel_report(
    etalone_items: list[dict], supplier_names: list[str], price_matrix: list[dict]
) -> bytes:
    wb = openpyxl.Workbook()

    # ── SHEET 1: Summary ──────────────────────────────────
    ws1 = wb.active
    ws1.title = "Сводка и Аналитика"
    ws1.freeze_panes = "A3"

    # Title row
    ws1.merge_cells("A1:J1")
    title_cell = ws1["A1"]
    title_cell.value = "📋 SMART BOM — Сводка и Аналитика"
    title_cell.font = Font(name="Calibri", bold=True, size=14, color=PURPLE)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    title_cell.fill = make_fill("FFF5F3FF")
    ws1.row_dimensions[1].height = 28

    # Header row
    headers_s1 = [
        "№",
        "Наименование",
        "Кол-во",
        "Победитель",
        "Цена/ед (Победитель)",
        "Сумма (Победитель)",
        "Резерв",
        "Цена/ед (Резерв)",
        "Сумма (Резерв)",
        "Разница (риск)",
    ]
    ws1.append(headers_s1)
    header_row = ws1[2]
    for cell in header_row:
        cell.fill = make_fill(PURPLE)
        cell.font = header_font(10)
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = make_border()
    ws1.row_dimensions[2].height = 32

    # Column widths
    col_widths_s1 = [5, 38, 9, 20, 22, 22, 20, 22, 22, 20]
    for i, w in enumerate(col_widths_s1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    grand_total_winner = 0
    grand_total_reserve = 0

    for idx, item in enumerate(price_matrix, 1):
        name = item["name"]
        qty = item["qty"]
        prices = item["prices"]  # {supplier_name: price or None}

        valid_prices = {k: v for k, v in prices.items() if v is not None}
        sorted_prices = sorted(valid_prices.items(), key=lambda x: x[1])

        winner_name = sorted_prices[0][0] if len(sorted_prices) > 0 else "—"
        winner_price = sorted_prices[0][1] if len(sorted_prices) > 0 else None
        reserve_name = sorted_prices[1][0] if len(sorted_prices) > 1 else "—"
        reserve_price = sorted_prices[1][1] if len(sorted_prices) > 1 else None

        winner_sum = winner_price * qty if winner_price else None
        reserve_sum = reserve_price * qty if reserve_price else None
        diff = (reserve_sum - winner_sum) if (winner_sum and reserve_sum) else None

        if winner_sum:
            grand_total_winner += winner_sum
        if reserve_sum:
            grand_total_reserve += reserve_sum

        row_data = [
            idx,
            name,
            qty,
            winner_name,
            winner_price if winner_price else "—",
            winner_sum if winner_sum else "—",
            reserve_name,
            reserve_price if reserve_price else "—",
            reserve_sum if reserve_sum else "—",
            diff if diff else "—",
        ]
        ws1.append(row_data)
        r = ws1.max_row
        bg = GRAY_BG if idx % 2 == 0 else WHITE
        for c_idx, cell in enumerate(ws1[r], 1):
            cell.border = make_border()
            cell.font = cell_font(9)
            cell.fill = make_fill(bg)
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            # Name column — left align
            if c_idx == 2:
                cell.alignment = Alignment(
                    horizontal="left", vertical="center", wrap_text=True
                )
            # Price / sum columns — number format
            if c_idx in (5, 6, 8, 9) and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
            if c_idx == 10 and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
                cell.font = Font(name="Calibri", size=9, color="FFB45309", bold=True)
        ws1.row_dimensions[r].height = 18

    # Grand Total row
    ws1.append([])
    ws1.append(
        [
            "",
            "ИТОГО (оптимальный сценарий)",
            "",
            "",
            "",
            grand_total_winner,
            "",
            "",
            grand_total_reserve,
            grand_total_reserve - grand_total_winner,
        ]
    )
    r = ws1.max_row
    for cell in ws1[r]:
        cell.fill = make_fill("FFF5F3FF")
        cell.border = make_border("medium")
        cell.font = Font(name="Calibri", bold=True, size=10, color=PURPLE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws1["B" + str(r)].alignment = Alignment(horizontal="left", vertical="center")
    ws1["F" + str(r)].number_format = "#,##0.00"
    ws1["I" + str(r)].number_format = "#,##0.00"
    ws1["J" + str(r)].number_format = "#,##0.00"
    ws1.row_dimensions[r].height = 22

    # ── SHEET 2: Detail ───────────────────────────────────
    ws2 = wb.create_sheet("Детализация")
    ws2.freeze_panes = "A3"

    ws2.merge_cells(f"A1:{get_column_letter(3 + len(supplier_names))}1")
    t2 = ws2["A1"]
    t2.value = "🔍 Smart BOM — Детализация цен по поставщикам"
    t2.font = Font(name="Calibri", bold=True, size=13, color=PURPLE)
    t2.fill = make_fill("FFF5F3FF")
    t2.alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 26

    headers_s2 = ["№", "Наименование (Эталон)", "Кол-во"] + [
        f"Цена [{n}]" for n in supplier_names
    ]
    ws2.append(headers_s2)
    hr2 = ws2[2]
    for i, cell in enumerate(hr2):
        cell.fill = make_fill(PURPLE if i < 3 else "FF4C1D95")
        cell.font = header_font(10)
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = make_border()
    ws2.row_dimensions[2].height = 30

    # Column widths
    ws2.column_dimensions["A"].width = 5
    ws2.column_dimensions["B"].width = 42
    ws2.column_dimensions["C"].width = 9
    for i in range(len(supplier_names)):
        ws2.column_dimensions[get_column_letter(4 + i)].width = 20

    green_fill = make_fill("FFdcfce7")

    for idx, item in enumerate(price_matrix, 1):
        prices = item["prices"]
        price_vals = [prices.get(n) for n in supplier_names]
        numeric_vals = [v for v in price_vals if v is not None]
        min_price = min(numeric_vals) if numeric_vals else None

        row_data = [idx, item["name"], item["qty"]] + price_vals
        ws2.append(row_data)
        r = ws2.max_row
        bg = GRAY_BG if idx % 2 == 0 else WHITE

        for c_idx, cell in enumerate(ws2[r], 1):
            cell.border = make_border()
            cell.font = cell_font(9)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = make_fill(bg)
            if c_idx == 2:
                cell.alignment = Alignment(
                    horizontal="left", vertical="center", wrap_text=True
                )
            # Highlight minimum price
            if (
                c_idx > 3
                and isinstance(cell.value, (int, float))
                and cell.value == min_price
            ):
                cell.fill = green_fill
                cell.font = Font(name="Calibri", bold=True, size=9, color=HEADER_GREEN)
            if c_idx > 3 and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
        ws2.row_dimensions[r].height = 18

    # Save
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.read()


# ─────────────────────────────────────────────────────────
# ENDPOINT
# ─────────────────────────────────────────────────────────
@app.post("/api/smart-bom/process")
async def process_bom(
    etalone: UploadFile = File(...),
    suppliers: List[UploadFile] = File(...),
    supplier_names: str = Form(...),
):
    try:
        names_list: list[str] = json.loads(supplier_names)
    except:
        names_list = [f"Поставщик {i+1}" for i in range(len(suppliers))]

    if len(names_list) != len(suppliers):
        names_list = [f"Поставщик {i+1}" for i in range(len(suppliers))]

    # Parse etalone
    etalone_bytes = await etalone.read()
    etalone_df = load_file(etalone_bytes, etalone.filename)
    name_col = find_name_col(etalone_df)
    qty_col = find_qty_col(etalone_df)

    if not name_col:
        raise HTTPException(
            400, detail="Не найдена колонка 'Наименование' в файле Эталона"
        )

    etalone_items = []
    for _, row in etalone_df.iterrows():
        n = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        if not n or n == "nan":
            continue
        try:
            q = float(row[qty_col]) if qty_col and pd.notna(row[qty_col]) else 1
        except:
            q = 1
        etalone_items.append({"name": n, "qty": q})

    if not etalone_items:
        raise HTTPException(400, detail="Эталон пуст или не содержит позиций")

    # Parse suppliers
    supplier_maps = []
    errors = []
    for i, sup_file in enumerate(suppliers):
        sup_bytes = await sup_file.read()
        try:
            mapping, nc, pc = parse_supplier(sup_bytes, sup_file.filename)
            supplier_maps.append(mapping)
        except HTTPException as e:
            errors.append(e.detail)
            supplier_maps.append({})

    # Build price matrix
    price_matrix = []
    for item in etalone_items:
        prices = {}
        for i, sup_map in enumerate(supplier_maps):
            prices[names_list[i]] = match_price(item["name"], sup_map)
        price_matrix.append(
            {"name": item["name"], "qty": item["qty"], "prices": prices}
        )

    # Generate Excel
    excel_bytes = generate_excel_report(etalone_items, names_list, price_matrix)

    filename = "SmartBOM_Report.xlsx"
    return StreamingResponse(
        io.BytesIO(excel_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Warnings": json.dumps(errors) if errors else "[]",
        },
    )


@app.get("/health")
def health():
    return {"status": "ok", "service": "Smart BOM API"}


@app.get("/")
def root():
    return {"message": "Smart BOM API — axralov.uz"}
