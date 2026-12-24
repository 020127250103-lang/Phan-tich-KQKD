import io
import re
import unicodedata
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ==============================================================================
# CẤU HÌNH TRANG & GIAO DIỆN
# ==============================================================================
st.set_page_config(
    page_title="Phân tích hiệu quả kinh doanh E-commerce",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

PRIMARY_COLOR = "#087E9B"
PALETTE = [
    "#087E9B",
    "#F28E2B",
    "#2A9D8F",
    "#E15759",
    "#59A14F",
    "#EDC948",
    "#76B7B2",
    "#B07AA1",
    "#4E79A7",
    "#FF9DA7",
]

st.markdown(
    """
    <style>
        .main-header {
            padding: 1rem 1.25rem;
            border-radius: 12px;
            background: linear-gradient(135deg, #087E9B 0%, #0E5A70 100%);
            color: #FFFFFF;
            margin-bottom: 1rem;
        }
        .main-header h1 {
            margin: 0;
            font-size: 1.75rem;
            font-weight: 700;
            color: #FFFFFF;
        }
        .main-header p {
            margin: 0.35rem 0 0 0;
            font-size: 0.95rem;
            color: rgba(255, 255, 255, 0.92);
        }
        div[data-testid="stMetric"] {
            border: 1px solid rgba(128, 128, 128, 0.22);
            border-radius: 10px;
            padding: 0.85rem 1rem;
            background-color: rgba(8, 126, 155, 0.04);
        }
        div[data-testid="stMetricValue"] {
            font-size: 1.45rem;
            font-weight: 700;
        }
        .section-note {
            font-size: 0.88rem;
            opacity: 0.82;
            margin-bottom: 0.5rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# TỪ ĐIỂN NHẬN DIỆN CỘT (TƯƠNG ĐỒNG NOTEBOOK + MỞ RỘNG TÙY CHỌN)
# ==============================================================================
REQUIRED_KEYS = ["date", "channel", "brand", "sku", "product", "quantity", "revenue"]
OPTIONAL_KEYS = ["include", "invoice", "promo", "invoice_status"]
ALL_KEYS = REQUIRED_KEYS + OPTIONAL_KEYS

FIELD_LABELS = {
    "date": "Ngày hóa đơn *",
    "channel": "Sàn / Kênh bán *",
    "brand": "Nhãn hàng *",
    "sku": "Mã hàng (SKU) *",
    "product": "Tên hàng *",
    "quantity": "Số lượng *",
    "revenue": "Doanh thu thực tế *",
    "include": "Sử dụng làm data phân tích (tùy chọn)",
    "invoice": "Số hóa đơn (tùy chọn)",
    "promo": "Hàng khuyến mại (tùy chọn)",
    "invoice_status": "Trạng thái hóa đơn (tùy chọn)",
}

ALIASES: Dict[str, List[str]] = {
    "date": ["ngay hoa don", "ngay hd", "ngay ban", "invoice date", "order date", "date"],
    "channel": ["san", "kenh ban", "nen tang", "platform", "channel", "marketplace"],
    "brand": ["nhan hang", "thuong hieu", "brand"],
    "sku": ["ma hang", "sku", "ma sku", "product code", "item sku"],
    "product": ["ten hang", "ten san pham", "product name", "item name", "product"],
    "quantity": ["so luong", "quantity", "qty", "sl"],
    "revenue": ["doanh thu thuc te", "doanh thu", "thanh tien", "revenue", "net sales", "sales amount"],
    "include": ["su dung lam data phan tich", "su dung phan tich", "data analysis", "include analysis"],
    "invoice": ["so hoa don", "so hd", "ma hoa don", "invoice no", "invoice number"],
    "promo": ["hang km", "khuyen mai", "promo", "promotion"],
    "invoice_status": ["trang thai hd", "trang thai hoa don", "invoice status"],
}

SHEET_NAME_HINTS = ["bang ke", "chi tiet", "hoa don", "invoice", "sales", "data", "du lieu"]
DEFAULT_LOCAL_FILES = ["TOP 5 MA HANG.xls", "TOP 5 MA HANG.xlsx", "data.xlsx", "data.xls", "data.csv"]


# ==============================================================================
# HÀM TIỆN ÍCH CHUẨN HÓA & ĐỌC DỮ LIỆU THÔNG MINH
# ==============================================================================
def norm(value: object) -> str:
    """Chuẩn hóa chuỗi: bỏ dấu tiếng Việt, chuyển thường, gom khoảng trắng."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    s = unicodedata.normalize("NFKD", str(value))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.replace("đ", "d").replace("Đ", "D")
    s = s.lower().strip()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def format_vnd(val: float) -> str:
    return f"{val:,.0f}".replace(",", ".")


def format_num(val: float) -> str:
    return f"{val:,.0f}".replace(",", ".")


def clean_sku_text(series: pd.Series) -> pd.Series:
    def _clean(v: object) -> str:
        if pd.isna(v):
            return "Chưa có mã SKU"
        if isinstance(v, (int, np.integer)):
            return str(int(v))
        if isinstance(v, (float, np.floating)):
            if np.isinf(v):
                return "Chưa có mã SKU"
            if float(v).is_integer():
                return str(int(v))
            return str(v).strip()
        s = str(v).strip()
        if s == "" or s.lower() in {"nan", "none", "null"}:
            return "Chưa có mã SKU"
        if re.fullmatch(r"\d+\.0+", s):
            return s.split(".")[0]
        return s

    return series.map(_clean)


def clean_category_text(series: pd.Series, fallback: str = "Chưa phân loại") -> pd.Series:
    def _clean(v: object) -> str:
        if pd.isna(v):
            return fallback
        s = str(v).strip()
        if s == "" or s.lower() in {"nan", "none", "null"}:
            return fallback
        return s

    return series.map(_clean)


def to_number(series: pd.Series) -> pd.Series:
    """Chuyển chuỗi số định dạng Việt Nam (1.234.567,89) hoặc Quốc tế (1,234.56) sang float."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    def convert(v: object) -> float:
        if pd.isna(v):
            return np.nan
        if isinstance(v, (int, float, np.number)):
            return float(v)
        s = str(v).strip().replace("₫", "").replace("VND", "").replace("vnđ", "").replace(" ", "")
        if s in {"", "-", "—", "–"}:
            return np.nan
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            parts = s.split(",")
            s = "".join(parts) if len(parts[-1]) == 3 and len(parts) > 1 else s.replace(",", ".")
        elif "." in s:
            parts = s.split(".")
            if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]):
                s = "".join(parts)
        try:
            return float(s)
        except ValueError:
            return np.nan

    return series.map(convert)


def parse_mixed_dates(series: pd.Series) -> pd.Series:
    """Phân tích ngày hóa đơn linh hoạt: chuỗi dd/MM/yyyy, datetime, hoặc Excel serial date."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return series

    parsed = pd.to_datetime(series, errors="coerce", dayfirst=True)
    # Nếu một số ô là Excel serial number (ví dụ 46181), thử parse lại riêng các ô đó
    if parsed.isna().any():
        num_vals = pd.to_numeric(series, errors="coerce")
        serial_mask = parsed.isna() & num_vals.between(20000, 80000)
        if serial_mask.any():
            parsed.loc[serial_mask] = pd.to_datetime(
                num_vals.loc[serial_mask], unit="D", origin="1899-12-30", errors="coerce"
            )
    return parsed


def is_xlsx_bytes(data: bytes) -> bool:
    return data[:4] == b"PK\x03\x04" and zipfile.is_zipfile(io.BytesIO(data))


def is_ole2_bytes(data: bytes) -> bool:
    return data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def score_header_row(row_values: List[object]) -> int:
    """Chấm điểm một dòng dựa trên số lượng tên cột khớp từ điển ALIASES."""
    normed = [norm(v) for v in row_values if v is not None and str(v).strip() != ""]
    if not normed:
        return 0
    matched = 0
    for key in ALL_KEYS:
        key_aliases = [norm(a) for a in ALIASES[key]]
        if any(a in normed for a in key_aliases):
            matched += 3 if key in REQUIRED_KEYS else 1
        elif any(any(a in cell for a in key_aliases) for cell in normed):
            matched += 2 if key in REQUIRED_KEYS else 1
    return matched


@st.cache_data(show_spinner=False)
def detect_file_structure(file_bytes: bytes, file_name: str) -> Dict:
    """Phát hiện định dạng thật của file, danh sách sheet, sheet tối ưu và dòng tiêu đề."""
    ext = Path(file_name).suffix.lower()

    if ext == ".csv":
        return {
            "kind": "csv",
            "engine": "csv",
            "sheets": ["CSV"],
            "best_sheet": "CSV",
            "best_header": 0,
            "warnings": [],
        }

    # Nhận diện engine dựa trên magic bytes (xử lý file .xlsx đổi đuôi .xls)
    warnings: List[str] = []
    engine: Optional[str] = None
    if is_xlsx_bytes(file_bytes):
        engine = "openpyxl"
        if ext == ".xls":
            warnings.append(
                f"File `{file_name}` có đuôi `.xls` nhưng định dạng thực tế là `.xlsx` (OOXML). "
                "Ứng dụng đã tự động đọc bằng engine `openpyxl`."
            )
    elif is_ole2_bytes(file_bytes):
        engine = "xlrd"
    else:
        # Thử HTML-as-xls trước khi báo lỗi
        snippet = file_bytes[:512].lower()
        if b"<html" in snippet or b"<table" in snippet:
            return {
                "kind": "html_excel",
                "engine": "html",
                "sheets": ["Sheet1"],
                "best_sheet": "Sheet1",
                "best_header": 0,
                "warnings": [
                    f"File `{file_name}` là bảng HTML có đuôi Excel. Ứng dụng đang đọc bằng bộ phân tích HTML."
                ],
            }
        raise ValueError(
            "Không nhận diện được định dạng file Excel. Vui lòng kiểm tra file `.xlsx`, `.xls` hoặc `.csv`."
        )

    sheets: List[str] = []
    best_sheet = ""
    best_header = 0
    best_score = -1

    if engine == "openpyxl":
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            sheets = wb.sheetnames
            for sh_name in sheets:
                ws = wb[sh_name]
                sheet_name_bonus = 2 if any(h in norm(sh_name) for h in SHEET_NAME_HINTS) else 0
                for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=True)):
                    sc = score_header_row(list(row))
                    if sc > 0:
                        total_sc = sc + sheet_name_bonus
                        if total_sc > best_score:
                            best_score = total_sc
                            best_sheet = sh_name
                            best_header = idx
        finally:
            wb.close()
    else:
        # xlrd cho file .xls BIFF cũ
        xl = pd.ExcelFile(io.BytesIO(file_bytes), engine="xlrd")
        sheets = list(xl.sheet_names)
        for sh_name in sheets:
            preview = pd.read_excel(xl, sheet_name=sh_name, header=None, nrows=15)
            sheet_name_bonus = 2 if any(h in norm(sh_name) for h in SHEET_NAME_HINTS) else 0
            for idx in range(len(preview)):
                sc = score_header_row(preview.iloc[idx].tolist())
                if sc > 0:
                    total_sc = sc + sheet_name_bonus
                    if total_sc > best_score:
                        best_score = total_sc
                        best_sheet = sh_name
                        best_header = idx

    if not best_sheet and sheets:
        best_sheet = sheets[0]
        best_header = 0

    return {
        "kind": "excel",
        "engine": engine,
        "sheets": sheets,
        "best_sheet": best_sheet,
        "best_header": best_header,
        "warnings": warnings,
    }


def make_unique_columns(cols: List[object]) -> List[str]:
    """Đảm bảo tên cột không trùng lặp và không bị rỗng."""
    seen: Dict[str, int] = {}
    out: List[str] = []
    for i, c in enumerate(cols):
        name = str(c).strip() if c is not None and not (isinstance(c, float) and np.isnan(c)) else ""
        if not name or name.startswith("Unnamed:"):
            name = f"Cột_{i + 1}"
        if name in seen:
            seen[name] += 1
            out.append(f"{name}_{seen[name]}")
        else:
            seen[name] = 0
            out.append(name)
    return out


@st.cache_data(show_spinner=False)
def read_data_frame(
    file_bytes: bytes,
    file_name: str,
    engine: str,
    sheet_name: str,
    header_row_zero_based: int,
) -> pd.DataFrame:
    if engine == "csv":
        for enc in ["utf-8-sig", "utf-8", "cp1258", "latin1"]:
            try:
                df = pd.read_csv(
                    io.BytesIO(file_bytes),
                    encoding=enc,
                    sep=None,
                    engine="python",
                    header=header_row_zero_based,
                    dtype=str,
                )
                df.columns = make_unique_columns(list(df.columns))
                return df
            except Exception:
                continue
        raise ValueError("Không đọc được file CSV. Hãy kiểm tra encoding hoặc dấu phân cách.")

    if engine == "html":
        tables = pd.read_html(io.BytesIO(file_bytes), header=header_row_zero_based)
        if not tables:
            raise ValueError("Không tìm thấy bảng dữ liệu trong file HTML/XLS.")
        df = tables[0]
        df.columns = make_unique_columns(list(df.columns))
        return df

    df = pd.read_excel(
        io.BytesIO(file_bytes),
        sheet_name=sheet_name,
        header=header_row_zero_based,
        engine=engine,
    )
    # Loại bỏ các dòng hoàn toàn trống ở cuối bảng
    df = df.dropna(how="all").reset_index(drop=True)
    df.columns = make_unique_columns(list(df.columns))
    return df


def find_best_column(columns: List[str], key: str) -> Optional[str]:
    norm_map = {}
    for c in columns:
        nc = norm(c)
        if nc and nc not in norm_map:
            norm_map[nc] = c

    # Ưu tiên khớp chính xác sau chuẩn hóa
    for alias in ALIASES[key]:
        na = norm(alias)
        if na in norm_map:
            return norm_map[na]

    # Sau đó mới tìm chứa cụm từ
    for alias in ALIASES[key]:
        na = norm(alias)
        for c in columns:
            nc = norm(c)
            if na and na in nc:
                return c
    return None


def auto_detect_columns(columns: List[str]) -> Dict[str, Optional[str]]:
    return {k: find_best_column(columns, k) for k in ALL_KEYS}


def is_flag_true(val: object) -> bool:
    if pd.isna(val):
        return False
    if isinstance(val, (bool, np.bool_)):
        return bool(val)
    s = str(val).strip()
    if s == "":
        return False
    if s in {"☒", "✓", "✔", "ü", "√"}:
        return True
    return norm(s) in {"x", "1", "true", "yes", "co", "checked"}


def prepare_dataset(
    raw: pd.DataFrame,
    col_map: Dict[str, Optional[str]],
    apply_include_filter: bool,
) -> Tuple[pd.DataFrame, Dict[str, int]]:
    stats = {
        "raw_rows": len(raw),
        "excluded_by_flag": 0,
        "invalid_dates": 0,
        "final_rows": 0,
    }
    df = pd.DataFrame(index=raw.index)
    df["_date"] = parse_mixed_dates(raw[col_map["date"]])
    df["_quantity"] = to_number(raw[col_map["quantity"]]).fillna(0.0)
    df["_revenue"] = to_number(raw[col_map["revenue"]]).fillna(0.0)
    df["_channel"] = clean_category_text(raw[col_map["channel"]], "Chưa phân loại")
    df["_brand"] = clean_category_text(raw[col_map["brand"]], "Chưa phân loại")
    df["_sku"] = clean_sku_text(raw[col_map["sku"]])
    df["_product"] = raw[col_map["product"]].fillna("").astype(str).str.strip()

    if col_map.get("include"):
        df["_include"] = raw[col_map["include"]].map(is_flag_true)
    else:
        df["_include"] = True

    if col_map.get("invoice"):
        df["_invoice"] = raw[col_map["invoice"]].fillna("").astype(str).str.strip()
    else:
        df["_invoice"] = ""

    if col_map.get("promo"):
        df["_is_promo"] = raw[col_map["promo"]].map(is_flag_true)
    else:
        df["_is_promo"] = False

    if col_map.get("invoice_status"):
        df["_invoice_status"] = clean_category_text(raw[col_map["invoice_status"]], "")
    else:
        df["_invoice_status"] = ""

    # Lọc theo cột đánh dấu dữ liệu phân tích nếu bật
    if col_map.get("include") and apply_include_filter:
        before = len(df)
        df = df[df["_include"]].copy()
        stats["excluded_by_flag"] = before - len(df)

    # Loại các dòng không có ngày hóa đơn hợp lệ
    stats["invalid_dates"] = int(df["_date"].isna().sum())
    df = df[df["_date"].notna()].copy()

    if not df.empty:
        df["_year"] = df["_date"].dt.year.astype(int)
        df["_month"] = df["_date"].dt.month.astype(int)
        df["_month_period"] = df["_date"].dt.to_period("M").astype(str)
        df["_quarter"] = "Q" + df["_date"].dt.quarter.astype(str)
        df["_quarter_period"] = df["_year"].astype(str) + "-" + df["_quarter"]
        df["_half"] = np.where(df["_month"] <= 6, "H1", "H2")
        df["_half_period"] = df["_year"].astype(str) + "-" + df["_half"]

    stats["final_rows"] = len(df)
    return df, stats


# ==============================================================================
# HÀM TÍNH TOÁN CHỈ TIÊU & BẢNG BÁO CÁO (ĐỒNG BỘ LOGIC NOTEBOOK)
# ==============================================================================
def compute_revenue_mix(data: pd.DataFrame, group_col: str, label: str) -> pd.DataFrame:
    total_rev = data["_revenue"].sum()
    out = (
        data.groupby(group_col, dropna=False)
        .agg(
            Doanh_thu=("_revenue", "sum"),
            So_luong=("_quantity", "sum"),
            So_SKU=("_sku", "nunique"),
        )
        .reset_index()
        .rename(columns={group_col: label})
    )
    out["Ty_trong_pct"] = np.where(total_rev != 0, out["Doanh_thu"] / total_rev * 100, 0.0)
    return out.sort_values("Doanh_thu", ascending=False).reset_index(drop=True)


def compute_top_sku(
    data: pd.DataFrame,
    period_col: str,
    period_name: str,
    top_n: int = 5,
    rank_by: str = "So_luong_ban",
) -> pd.DataFrame:
    grouped = (
        data.groupby([period_col, "_sku", "_product"], dropna=False)
        .agg(
            So_luong_ban=("_quantity", "sum"),
            Doanh_thu=("_revenue", "sum"),
        )
        .reset_index()
    )
    secondary = "Doanh_thu" if rank_by == "So_luong_ban" else "So_luong_ban"
    grouped = grouped.sort_values(
        [period_col, rank_by, secondary],
        ascending=[True, False, False],
    )
    grouped["Xep_hang"] = grouped.groupby(period_col).cumcount() + 1
    result = grouped[grouped["Xep_hang"] <= top_n].copy()
    result = result.rename(
        columns={
            period_col: period_name,
            "_sku": "Mã SKU",
            "_product": "Tên sản phẩm",
            "So_luong_ban": "Số lượng bán",
            "Doanh_thu": "Doanh thu",
        }
    )
    return result[[period_name, "Xep_hang", "Mã SKU", "Tên sản phẩm", "Số lượng bán", "Doanh thu"]].reset_index(
        drop=True
    )


def compute_monthly_summary(data: pd.DataFrame, has_invoice: bool) -> pd.DataFrame:
    agg_dict = {
        "Doanh_thu": ("_revenue", "sum"),
        "So_luong": ("_quantity", "sum"),
    }
    if has_invoice:
        agg_dict["So_hoa_don"] = ("_invoice", lambda s: s[s != ""].nunique())
    monthly = (
        data.groupby("_month_period")
        .agg(**agg_dict)
        .reset_index()
        .rename(columns={"_month_period": "Tháng"})
        .sort_values("Tháng")
        .reset_index(drop=True)
    )
    monthly["Tang_truong_MoM_pct"] = monthly["Doanh_thu"].pct_change() * 100
    return monthly


def generate_insights(
    df: pd.DataFrame,
    brand_mix: pd.DataFrame,
    channel_mix: pd.DataFrame,
    monthly_revenue: pd.DataFrame,
    top_year: pd.DataFrame,
    rank_label: str,
) -> List[Tuple[str, str]]:
    """Sinh danh sách nhận xét và cảnh báo tự động: (loại: info/warning/success, nội dung)."""
    items: List[Tuple[str, str]] = []
    total_rev = df["_revenue"].sum()

    if not brand_mix.empty:
        b = brand_mix.iloc[0]
        items.append(
            (
                "info",
                f"Nhãn hàng đóng góp doanh thu lớn nhất là **{b['Nhãn hàng']}**, "
                f"đạt **{format_vnd(b['Doanh_thu'])} đ** (**{b['Ty_trong_pct']:.2f}%** tổng doanh thu).",
            )
        )
        if b["Ty_trong_pct"] >= 50:
            items.append(
                (
                    "warning",
                    f"**Cảnh báo tập trung nhãn hàng:** doanh thu phụ thuộc lớn vào **{b['Nhãn hàng']}** "
                    f"(**{b['Ty_trong_pct']:.2f}%** ≥ 50%). Nên theo dõi rủi ro phụ thuộc nguồn hàng/thương hiệu.",
                )
            )

    if not channel_mix.empty:
        c = channel_mix.iloc[0]
        items.append(
            (
                "info",
                f"Sàn/kênh đóng góp doanh thu lớn nhất là **{c['Sàn']}**, "
                f"đạt **{format_vnd(c['Doanh_thu'])} đ** (**{c['Ty_trong_pct']:.2f}%** tổng doanh thu).",
            )
        )
        if c["Ty_trong_pct"] >= 70:
            items.append(
                (
                    "warning",
                    f"**Cảnh báo tập trung kênh bán:** doanh thu phụ thuộc lớn vào **{c['Sàn']}** "
                    f"(**{c['Ty_trong_pct']:.2f}%** ≥ 70%). Cần đánh giá rủi ro về chính sách và chi phí sàn.",
                )
            )

    # Cảnh báo tỷ trọng dữ liệu chưa phân loại sàn hoặc nhãn hàng
    unclassified_chan = channel_mix[channel_mix["Sàn"] == "Chưa phân loại"]
    if not unclassified_chan.empty and total_rev > 0:
        pct = float(unclassified_chan["Ty_trong_pct"].iloc[0])
        if pct >= 10:
            items.append(
                (
                    "warning",
                    f"**Lưu ý phân loại kênh bán:** có **{pct:.2f}%** doanh thu "
                    f"({format_vnd(float(unclassified_chan['Doanh_thu'].iloc[0]))} đ) chưa gắn sàn. "
                    "Bạn có thể bật bộ lọc *Chỉ giữ dòng đã phân loại sàn* ở thanh bên để tách riêng kênh E-commerce.",
                )
            )

    if len(monthly_revenue) >= 2:
        first_row = monthly_revenue.iloc[0]
        last_row = monthly_revenue.iloc[-1]
        if first_row["Doanh_thu"] != 0:
            change = (last_row["Doanh_thu"] / first_row["Doanh_thu"] - 1) * 100
            direction = "tăng" if change >= 0 else "giảm"
            kind = "success" if change >= 0 else "warning"
            items.append(
                (
                    kind,
                    f"Doanh thu tháng cuối (**{last_row['Tháng']}**: {format_vnd(last_row['Doanh_thu'])} đ) "
                    f"**{direction} {abs(change):.2f}%** so với tháng đầu "
                    f"(**{first_row['Tháng']}**: {format_vnd(first_row['Doanh_thu'])} đ).",
                )
            )
        peak_row = monthly_revenue.loc[monthly_revenue["Doanh_thu"].idxmax()]
        low_row = monthly_revenue.loc[monthly_revenue["Doanh_thu"].idxmin()]
        items.append(
            (
                "info",
                f"Tháng đạt đỉnh doanh thu: **{peak_row['Tháng']}** ({format_vnd(peak_row['Doanh_thu'])} đ) | "
                f"Tháng thấp nhất: **{low_row['Tháng']}** ({format_vnd(low_row['Doanh_thu'])} đ).",
            )
        )

    if not top_year.empty:
        sort_col = "Số lượng bán" if rank_label == "Số lượng bán" else "Doanh thu"
        best = top_year.sort_values(sort_col, ascending=False).iloc[0]
        items.append(
            (
                "success",
                f"SKU dẫn đầu trong bảng Top năm (xếp theo {rank_label.lower()}) là "
                f"**{best['Mã SKU']} – {best['Tên sản phẩm']}**, "
                f"đạt **{format_num(best['Số lượng bán'])}** đơn vị "
                f"(doanh thu: **{format_vnd(best['Doanh thu'])} đ**).",
            )
        )

    # Cảnh báo hàng tặng/doanh thu 0
    zero_rev_rows = df[(df["_revenue"] == 0) & (df["_quantity"] > 0)]
    if not zero_rev_rows.empty:
        items.append(
            (
                "warning",
                f"**Lưu ý hàng khuyến mại / doanh thu = 0:** đang có **{len(zero_rev_rows):,}** dòng "
                f"với tổng số lượng **{format_num(zero_rev_rows['_quantity'].sum())}** đơn vị có doanh thu = 0 đ. "
                "Nếu xếp hạng Top SKU theo số lượng, các mã hàng tặng có thể xuất hiện trong bảng Top.",
            )
        )

    items.append(
        (
            "info",
            "Nên kết hợp thêm **giá vốn, chi phí quảng cáo, phí sàn, hoàn/hủy và chi phí fulfillment** "
            "để đánh giá lợi nhuận thực chất; doanh thu cao chưa đồng nghĩa hiệu quả sinh lời cao.",
        )
    )
    return items


def build_excel_report(
    df: pd.DataFrame,
    brand_mix: pd.DataFrame,
    channel_mix: pd.DataFrame,
    top_month: pd.DataFrame,
    top_quarter: pd.DataFrame,
    top_half: pd.DataFrame,
    top_year: pd.DataFrame,
    monthly_revenue: pd.DataFrame,
    monthly_channel: pd.DataFrame,
    insights: List[Tuple[str, str]],
    include_filtered_data: bool = False,
) -> bytes:
    """Xuất báo cáo Excel gồm đầy đủ các sheet như notebook, có định dạng chuẩn."""
    summary_export = pd.DataFrame(
        {
            "Chỉ tiêu": [
                "Tổng doanh thu",
                "Tổng số lượng bán",
                "Số SKU",
                "Số nhãn hàng",
                "Số sàn/kênh bán",
                "Số dòng dữ liệu",
                "Từ ngày",
                "Đến ngày",
            ],
            "Giá trị": [
                df["_revenue"].sum(),
                df["_quantity"].sum(),
                int(df["_sku"].nunique()),
                int(df["_brand"].nunique()),
                int(df["_channel"].nunique()),
                len(df),
                df["_date"].min().date(),
                df["_date"].max().date(),
            ],
        }
    )
    comments_export = pd.DataFrame(
        {"Loại": [k for k, _ in insights], "Nhận xét": [re.sub(r"\*\*", "", msg) for _, msg in insights]}
    )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary_export.to_excel(writer, sheet_name="Tong_quan", index=False)
        brand_mix.to_excel(writer, sheet_name="Doanh_thu_nhan_hang", index=False)
        channel_mix.to_excel(writer, sheet_name="Doanh_thu_san", index=False)
        top_month.to_excel(writer, sheet_name="Top_SKU_thang", index=False)
        top_quarter.to_excel(writer, sheet_name="Top_SKU_quy", index=False)
        top_half.to_excel(writer, sheet_name="Top_SKU_ban_nien", index=False)
        top_year.to_excel(writer, sheet_name="Top_SKU_nam", index=False)
        monthly_revenue.to_excel(writer, sheet_name="Doanh_thu_thang", index=False)
        monthly_channel.to_excel(writer, sheet_name="Doanh_thu_thang_san", index=False)
        comments_export.to_excel(writer, sheet_name="Nhan_xet", index=False)

        if include_filtered_data:
            export_cols = df[
                [
                    "_date",
                    "_month_period",
                    "_quarter_period",
                    "_channel",
                    "_brand",
                    "_sku",
                    "_product",
                    "_quantity",
                    "_revenue",
                    "_is_promo",
                ]
            ].rename(
                columns={
                    "_date": "Ngày hóa đơn",
                    "_month_period": "Tháng",
                    "_quarter_period": "Quý",
                    "_channel": "Sàn",
                    "_brand": "Nhãn hàng",
                    "_sku": "Mã SKU",
                    "_product": "Tên sản phẩm",
                    "_quantity": "Số lượng",
                    "_revenue": "Doanh thu thực tế",
                    "_is_promo": "Hàng KM",
                }
            )
            export_cols.to_excel(writer, sheet_name="Du_lieu_loc", index=False)

        # Định dạng đẹp cho tất cả các sheet
        header_fill = PatternFill("solid", fgColor="087E9B")
        header_font = Font(bold=True, color="FFFFFF")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 26

            headers = [cell.value for cell in ws[1]]
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align

            for col_idx, col_cells in enumerate(ws.columns, start=1):
                col_letter = get_column_letter(col_idx)
                header_text = norm(headers[col_idx - 1])
                if any(k in header_text for k in ["ty trong", "tang truong", "pct"]):
                    for c in col_cells[1:]:
                        if isinstance(c.value, (int, float)) and not pd.isna(c.value):
                            c.number_format = '0.00"%"'
                elif any(k in header_text for k in ["doanh thu", "so luong", "so sku", "so hoa don", "gia tri"]):
                    for c in col_cells[1:]:
                        if isinstance(c.value, (int, float)) and not pd.isna(c.value):
                            c.number_format = "#,##0"
                elif "ngay" in header_text:
                    for c in col_cells[1:]:
                        if c.value is not None:
                            c.number_format = "dd/mm/yyyy"

                max_len = max(
                    (len(str(c.value)) if c.value is not None else 0) for c in col_cells[:250]
                )
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)

    return buffer.getvalue()


def find_default_local_file() -> Optional[Path]:
    base_dir = Path(__file__).resolve().parent
    for name in DEFAULT_LOCAL_FILES:
        candidate = base_dir / name
        if candidate.is_file():
            return candidate
    return None


# ==============================================================================
# GIAO DIỆN CHÍNH
# ==============================================================================
st.markdown(
    """
    <div class="main-header">
        <h1>📊 Phân tích hiệu quả kinh doanh E-commerce</h1>
        <p>Tự động đọc bảng kê chi tiết hóa đơn (Excel/CSV), phân tích cơ cấu doanh thu, Top SKU, xu hướng theo tháng, nhận xét cảnh báo và xuất báo cáo Excel chuẩn hóa.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ------------------------------------------------------------------------------
# SIDEBAR: NGUỒN DỮ LIỆU
# ------------------------------------------------------------------------------
with st.sidebar:
    st.header("1. Nguồn dữ liệu")
    uploaded_file = st.file_uploader(
        "Tải lên file dữ liệu (.xlsx, .xls, .csv)",
        type=["xlsx", "xls", "csv"],
        help="Hỗ trợ cả file .xlsx, .xls cũ và file .xlsx đổi đuôi .xls.",
    )

    local_default = find_default_local_file()
    file_bytes: Optional[bytes] = None
    file_name: Optional[str] = None

    if uploaded_file is not None:
        file_bytes = uploaded_file.getvalue()
        file_name = uploaded_file.name
        st.success(f"Đã tải lên: **{file_name}**")
    elif local_default is not None:
        use_sample = st.checkbox(
            f"Sử dụng file sẵn có: `{local_default.name}`",
            value=True,
            help="Tự động nạp file dữ liệu có sẵn trong cùng thư mục với app.py.",
        )
        if use_sample:
            file_bytes = local_default.read_bytes()
            file_name = local_default.name

if file_bytes is None or file_name is None:
    st.info(
        "👈 Vui lòng tải lên file dữ liệu Excel/CSV (`.xlsx`, `.xls`, `.csv`) ở thanh bên trái để bắt đầu phân tích."
    )
    with st.expander("📋 Cấu trúc cột khuyến nghị"):
        st.markdown(
            """
            Ứng dụng tự động dò tên cột phổ biến (tiếng Việt/tiếng Anh), không phân biệt hoa thường hay dấu:
            - **Ngày hóa đơn** (`Ngày hóa đơn`, `Invoice Date`, `Order Date`, ...)
            - **Sàn / Kênh bán** (`SÀN`, `Kênh bán`, `Platform`, ...)
            - **Nhãn hàng** (`Nhãn hàng`, `Thương hiệu`, `Brand`, ...)
            - **Mã hàng (SKU)** (`Mã hàng`, `SKU`, `Product Code`, ...)
            - **Tên hàng** (`Tên hàng`, `Tên sản phẩm`, `Product Name`, ...)
            - **Số lượng** (`Số lượng`, `Quantity`, `Qty`, ...)
            - **Doanh thu thực tế** (`Doanh thu thực tế`, `Doanh thu`, `Thành tiền`, ...)
            - **Tùy chọn:** `Sử dụng làm data phân tích`, `Số hóa đơn`, `Hàng KM`, `Trạng thái HĐ`.
            """
        )
    st.stop()

# Phát hiện cấu trúc file (sheet & header row)
try:
    structure = detect_file_structure(file_bytes, file_name)
except Exception as exc:
    st.error(f"Không thể phân tích cấu trúc file `{file_name}`: {exc}")
    st.stop()

for warn_msg in structure["warnings"]:
    st.sidebar.caption(f"ℹ️ {warn_msg}")

with st.sidebar:
    with st.expander("⚙️ Cấu hình sheet & ánh xạ cột", expanded=False):
        if structure["kind"] == "excel":
            default_idx = (
                structure["sheets"].index(structure["best_sheet"])
                if structure["best_sheet"] in structure["sheets"]
                else 0
            )
            selected_sheet = st.selectbox("Chọn sheet dữ liệu", structure["sheets"], index=default_idx)
        else:
            selected_sheet = structure["best_sheet"]

        header_row_1based = st.number_input(
            "Dòng tiêu đề (bắt đầu từ 1)",
            min_value=1,
            max_value=30,
            value=int(structure["best_header"]) + 1,
            step=1,
            help="Ví dụ: sheet 'Bảng kê chi tiết HĐ đã sử dụng' có tiêu đề ở dòng 5.",
        )

try:
    raw_df = read_data_frame(
        file_bytes=file_bytes,
        file_name=file_name,
        engine=structure["engine"],
        sheet_name=selected_sheet,
        header_row_zero_based=int(header_row_1based) - 1,
    )
except Exception as exc:
    st.error(f"Lỗi khi đọc sheet `{selected_sheet}` (dòng tiêu đề {header_row_1based}): {exc}")
    st.stop()

if raw_df.empty:
    st.warning("Sheet được chọn không có dữ liệu. Vui lòng chọn sheet khác hoặc kiểm tra dòng tiêu đề.")
    st.stop()

auto_cols = auto_detect_columns(list(raw_df.columns))
col_options = ["(Không chọn)"] + list(raw_df.columns)
col_map: Dict[str, Optional[str]] = {}

with st.sidebar:
    with st.expander("🧩 Kiểm tra / ghi đè cột dữ liệu", expanded=any(auto_cols[k] is None for k in REQUIRED_KEYS)):
        for key in ALL_KEYS:
            detected = auto_cols.get(key)
            idx = col_options.index(detected) if detected in col_options else 0
            choice = st.selectbox(
                FIELD_LABELS[key],
                col_options,
                index=idx,
                key=f"col_map_{selected_sheet}_{header_row_1based}_{key}",
            )
            col_map[key] = None if choice == "(Không chọn)" else choice

missing_required = [FIELD_LABELS[k] for k in REQUIRED_KEYS if not col_map.get(k)]
if missing_required:
    st.error(
        "Thiếu các cột bắt buộc sau — hãy chọn đúng sheet/dòng tiêu đề hoặc ánh xạ thủ công ở thanh bên:\n- "
        + "\n- ".join(missing_required)
    )
    st.write("Xem trước 5 dòng đầu của bảng hiện tại:", raw_df.head(5))
    st.stop()

# ------------------------------------------------------------------------------
# SIDEBAR: QUY TẮC LÀM SẠCH & BỘ LỌC TƯƠNG TÁC
# ------------------------------------------------------------------------------
with st.sidebar:
    st.header("2. Quy tắc làm sạch dữ liệu")
    apply_include_filter = False
    if col_map.get("include"):
        apply_include_filter = st.checkbox(
            f"Lọc theo cột '{col_map['include']}'",
            value=True,
            help="Chỉ giữ các dòng được đánh dấu hợp lệ (x, 1, true, yes, có, ✓).",
        )

    exclude_promo = False
    if col_map.get("promo"):
        exclude_promo = st.checkbox(
            "Loại trừ dòng hàng khuyến mại",
            value=False,
            help=f"Dựa vào cột '{col_map['promo']}'. Mặc định tắt để khớp 100% logic notebook.",
        )

    exclude_unclassified_channel = st.checkbox(
        "Chỉ giữ dòng đã phân loại sàn",
        value=False,
        help="Loại bỏ các dòng không thuộc sàn/kênh nào (gắn nhãn 'Chưa phân loại').",
    )

base_df, clean_stats = prepare_dataset(raw_df, col_map, apply_include_filter)

if base_df.empty:
    st.error("Không còn dữ liệu hợp lệ sau khi lọc ngày hóa đơn / cột đánh dấu phân tích.")
    st.stop()

if exclude_promo:
    base_df = base_df[~base_df["_is_promo"]].copy()
if exclude_unclassified_channel:
    base_df = base_df[base_df["_channel"] != "Chưa phân loại"].copy()

if base_df.empty:
    st.warning("Không còn dòng dữ liệu nào sau khi áp dụng quy tắc loại trừ.")
    st.stop()

with st.sidebar:
    st.header("3. Bộ lọc phân tích")
    min_d = base_df["_date"].min().date()
    max_d = base_df["_date"].max().date()
    date_range = st.date_input(
        "Khoảng thời gian",
        value=(min_d, max_d),
        min_value=min_d,
        max_value=max_d,
    )
    if isinstance(date_range, tuple) and len(date_range) == 2:
        start_d, end_d = date_range
    else:
        start_d, end_d = min_d, max_d

    all_channels = sorted(base_df["_channel"].unique().tolist())
    sel_channels = st.multiselect("Sàn / Kênh bán", options=all_channels, default=all_channels)

    all_brands = sorted(base_df["_brand"].unique().tolist())
    sel_brands = st.multiselect("Nhãn hàng", options=all_brands, default=all_brands)

    search_text = st.text_input("Tìm nhanh Mã SKU / Tên sản phẩm", value="").strip()

# Áp dụng bộ lọc tương tác
df = base_df[
    (base_df["_date"].dt.date >= start_d)
    & (base_df["_date"].dt.date <= end_d)
    & (base_df["_channel"].isin(sel_channels))
    & (base_df["_brand"].isin(sel_brands))
].copy()

if search_text:
    q = norm(search_text)
    mask_search = df["_sku"].map(norm).str.contains(q, regex=False) | df["_product"].map(norm).str.contains(
        q, regex=False
    )
    df = df[mask_search].copy()

if df.empty:
    st.warning("Không có dữ liệu khớp với bộ lọc hiện tại. Hãy nới rộng điều kiện lọc ở thanh bên trái.")
    st.stop()

# Thanh thông tin trạng thái dữ liệu
st.caption(
    f"📄 Nguồn: **{file_name}** · Sheet: **{selected_sheet}** (tiêu đề dòng {int(header_row_1based)}) · "
    f"Kỳ dữ liệu: **{df['_date'].min():%d/%m/%Y} – {df['_date'].max():%d/%m/%Y}** · "
    f"Hiển thị **{len(df):,}** / {clean_stats['raw_rows']:,} dòng gốc"
    + (f" (đã loại {clean_stats['excluded_by_flag']:,} dòng không chọn phân tích" if clean_stats["excluded_by_flag"] else "")
    + (f", {clean_stats['invalid_dates']:,} dòng lỗi ngày" if clean_stats["invalid_dates"] else "")
    + (")" if (clean_stats["excluded_by_flag"] or clean_stats["invalid_dates"]) else "")
)

# ------------------------------------------------------------------------------
# TÍNH TOÁN CHÍNH
# ------------------------------------------------------------------------------
total_revenue = float(df["_revenue"].sum())
total_qty = float(df["_quantity"].sum())
sku_count = int(df["_sku"].nunique())
brand_count = int(df["_brand"].nunique())
channel_count = int(df["_channel"].nunique())
has_invoice_col = bool(col_map.get("invoice")) and (df["_invoice"] != "").any()
invoice_count = int(df.loc[df["_invoice"] != "", "_invoice"].nunique()) if has_invoice_col else 0

brand_mix = compute_revenue_mix(df, "_brand", "Nhãn hàng")
channel_mix = compute_revenue_mix(df, "_channel", "Sàn")
monthly_revenue = compute_monthly_summary(df, has_invoice_col)
monthly_channel = (
    df.pivot_table(
        index="_month_period",
        columns="_channel",
        values="_revenue",
        aggfunc="sum",
        fill_value=0,
    )
    .reset_index()
    .rename(columns={"_month_period": "Tháng"})
    .sort_values("Tháng")
    .reset_index(drop=True)
)
monthly_brand = (
    df.pivot_table(
        index="_month_period",
        columns="_brand",
        values="_revenue",
        aggfunc="sum",
        fill_value=0,
    )
    .reset_index()
    .rename(columns={"_month_period": "Tháng"})
    .sort_values("Tháng")
    .reset_index(drop=True)
)

# ------------------------------------------------------------------------------
# KPI TỔNG QUAN
# ------------------------------------------------------------------------------
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Tổng doanh thu", f"{format_vnd(total_revenue)} đ")
k2.metric("Tổng số lượng bán", format_num(total_qty))
k3.metric("Số SKU", f"{sku_count:,}")
k4.metric("Số nhãn hàng", f"{brand_count:,}")
k5.metric("Số sàn / kênh", f"{channel_count:,}")

sub_stats = []
if has_invoice_col and invoice_count > 0:
    sub_stats.append(f"Số hóa đơn: **{invoice_count:,}**")
    sub_stats.append(f"Giá trị TB/hóa đơn: **{format_vnd(total_revenue / invoice_count)} đ**")
if total_qty > 0:
    sub_stats.append(f"Đơn giá TB/đơn vị: **{format_vnd(total_revenue / total_qty)} đ**")
if sub_stats:
    st.markdown(f"<p class='section-note'>{' &nbsp;|&nbsp; '.join(sub_stats)}</p>", unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# TABS BÁO CÁO
# ------------------------------------------------------------------------------
tab_overview, tab_top_sku, tab_trend, tab_insights, tab_export = st.tabs(
    [
        "🏢 Tổng quan & Cơ cấu",
        "🏆 Top SKU bán chạy",
        "📈 Xu hướng doanh thu",
        "💡 Nhận xét & Cảnh báo",
        "📥 Dữ liệu & Xuất báo cáo",
    ]
)

# --- TAB 1: TỔNG QUAN & CƠ CẤU ---
with tab_overview:
    col_left, col_right = st.columns(2)

    with col_left:
        st.subheader("Tỷ trọng doanh thu theo nhãn hàng (Top 10)")
        brand_plot = brand_mix.head(10).sort_values("Ty_trong_pct", ascending=True)
        fig_brand = px.bar(
            brand_plot,
            x="Ty_trong_pct",
            y="Nhãn hàng",
            orientation="h",
            text=brand_plot["Ty_trong_pct"].map(lambda v: f"{v:.1f}%"),
            color_discrete_sequence=[PRIMARY_COLOR],
            hover_data={"Doanh_thu": ":,.0f", "So_luong": ":,.0f", "So_SKU": True, "Ty_trong_pct": ":.2f"},
            labels={
                "Ty_trong_pct": "Tỷ trọng (%)",
                "Doanh_thu": "Doanh thu (đ)",
                "So_luong": "Số lượng",
                "So_SKU": "Số SKU",
            },
        )
        fig_brand.update_traces(textposition="outside", cliponaxis=False)
        fig_brand.update_layout(height=390, margin=dict(l=10, r=45, t=20, b=20), yaxis_title="")
        st.plotly_chart(fig_brand, use_container_width=True)

    with col_right:
        st.subheader("Tỷ trọng doanh thu theo sàn / kênh bán")
        fig_chan = px.pie(
            channel_mix,
            values="Doanh_thu",
            names="Sàn",
            hole=0.42,
            color_discrete_sequence=PALETTE,
            hover_data={"So_luong": ":,.0f", "So_SKU": True},
            labels={"Doanh_thu": "Doanh thu (đ)", "So_luong": "Số lượng", "So_SKU": "Số SKU"},
        )
        fig_chan.update_traces(textposition="inside", textinfo="percent+label")
        fig_chan.update_layout(height=390, margin=dict(l=10, r=10, t=20, b=20), legend_title_text="Sàn")
        st.plotly_chart(fig_chan, use_container_width=True)

    st.markdown("---")
    tbl_col1, tbl_col2 = st.columns(2)

    with tbl_col1:
        st.markdown("**Bảng cơ cấu doanh thu theo nhãn hàng**")
        st.dataframe(
            brand_mix,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Doanh_thu": st.column_config.NumberColumn("Doanh thu (đ)", format="localized"),
                "So_luong": st.column_config.NumberColumn("Số lượng", format="localized"),
                "So_SKU": st.column_config.NumberColumn("Số SKU", format="%d"),
                "Ty_trong_pct": st.column_config.ProgressColumn(
                    "Tỷ trọng (%)", format="%.2f%%", min_value=0, max_value=100
                ),
            },
        )

    with tbl_col2:
        st.markdown("**Bảng cơ cấu doanh thu theo sàn**")
        st.dataframe(
            channel_mix,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Doanh_thu": st.column_config.NumberColumn("Doanh thu (đ)", format="localized"),
                "So_luong": st.column_config.NumberColumn("Số lượng", format="localized"),
                "So_SKU": st.column_config.NumberColumn("Số SKU", format="%d"),
                "Ty_trong_pct": st.column_config.ProgressColumn(
                    "Tỷ trọng (%)", format="%.2f%%", min_value=0, max_value=100
                ),
            },
        )

    if len(brand_mix) >= 1 and len(channel_mix) >= 1:
        st.markdown("**Phân bổ doanh thu: Nhãn hàng × Sàn**")
        cross_df = (
            df.groupby(["_brand", "_channel"], dropna=False)["_revenue"]
            .sum()
            .reset_index()
            .rename(columns={"_brand": "Nhãn hàng", "_channel": "Sàn", "_revenue": "Doanh thu"})
        )
        fig_cross = px.bar(
            cross_df,
            x="Nhãn hàng",
            y="Doanh thu",
            color="Sàn",
            barmode="stack",
            color_discrete_sequence=PALETTE,
            labels={"Doanh thu": "Doanh thu (đ)"},
        )
        fig_cross.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=20))
        st.plotly_chart(fig_cross, use_container_width=True)

# --- TAB 2: TOP SKU BÁN CHẠY ---
with tab_top_sku:
    ctrl1, ctrl2 = st.columns([1, 1])
    with ctrl1:
        top_n = st.slider("Số lượng SKU hiển thị mỗi kỳ (Top N)", min_value=3, max_value=20, value=5)
    with ctrl2:
        rank_choice = st.radio(
            "Tiêu chí xếp hạng",
            options=["Số lượng bán", "Doanh thu"],
            horizontal=True,
            help="Mặc định trong notebook là xếp hạng theo tổng Số lượng bán.",
        )

    rank_col_internal = "So_luong_ban" if rank_choice == "Số lượng bán" else "Doanh_thu"
    top_month = compute_top_sku(df, "_month_period", "Tháng", top_n=top_n, rank_by=rank_col_internal)
    top_quarter = compute_top_sku(df, "_quarter_period", "Quý", top_n=top_n, rank_by=rank_col_internal)
    top_half = compute_top_sku(df, "_half_period", "Bán niên", top_n=top_n, rank_by=rank_col_internal)
    top_year = compute_top_sku(df, "_year", "Năm", top_n=top_n, rank_by=rank_col_internal)

    st_m, st_q, st_h, st_y = st.tabs(["Theo tháng", "Theo quý", "Theo bán niên", "Theo năm"])

    def render_top_period(sub_df: pd.DataFrame, period_col: str, key_prefix: str) -> None:
        periods = sorted(sub_df[period_col].unique().tolist(), reverse=True)
        selected_period = st.selectbox(
            f"Chọn {period_col.lower()} để vẽ biểu đồ (bảng dưới có thể xem tất cả)",
            options=["Tất cả"] + [str(p) for p in periods],
            key=f"period_pick_{key_prefix}",
        )
        if selected_period != "Tất cả":
            chart_df = sub_df[sub_df[period_col].astype(str) == selected_period].copy()
            chart_title = f"Top {top_n} SKU {period_col.lower()} {selected_period} theo {rank_choice}"
        else:
            latest = str(periods[0])
            chart_df = sub_df[sub_df[period_col].astype(str) == latest].copy()
            chart_title = f"Top {top_n} SKU kỳ gần nhất ({latest}) theo {rank_choice}"

        chart_df["Nhãn"] = chart_df.apply(
            lambda r: f"{r['Mã SKU']} – {str(r['Tên sản phẩm'])[:38]}"
            + ("..." if len(str(r["Tên sản phẩm"])) > 38 else ""),
            axis=1,
        )
        chart_df = chart_df.sort_values(rank_choice, ascending=True)
        fig_top = px.bar(
            chart_df,
            x=rank_choice,
            y="Nhãn",
            orientation="h",
            title=chart_title,
            text=chart_df[rank_choice].map(format_num),
            color_discrete_sequence=[PRIMARY_COLOR],
            hover_data={"Mã SKU": True, "Tên sản phẩm": True, "Số lượng bán": ":,.0f", "Doanh thu": ":,.0f"},
        )
        fig_top.update_traces(textposition="outside", cliponaxis=False)
        fig_top.update_layout(height=max(300, len(chart_df) * 44), margin=dict(l=10, r=55, t=42, b=20), yaxis_title="")
        st.plotly_chart(fig_top, use_container_width=True)

        view_df = sub_df if selected_period == "Tất cả" else sub_df[sub_df[period_col].astype(str) == selected_period]
        st.dataframe(
            view_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Xep_hang": st.column_config.NumberColumn("Hạng", format="%d"),
                "Số lượng bán": st.column_config.NumberColumn("Số lượng bán", format="localized"),
                "Doanh thu": st.column_config.NumberColumn("Doanh thu (đ)", format="localized"),
            },
        )

    with st_m:
        render_top_period(top_month, "Tháng", "month")
    with st_q:
        render_top_period(top_quarter, "Quý", "quarter")
    with st_h:
        render_top_period(top_half, "Bán niên", "half")
    with st_y:
        render_top_period(top_year, "Năm", "year")

# --- TAB 3: XU HƯỚNG DOANH THU ---
with tab_trend:
    st.subheader("Xu hướng doanh thu & sản lượng theo tháng")
    fig_trend = go.Figure()
    fig_trend.add_trace(
        go.Scatter(
            x=monthly_revenue["Tháng"],
            y=monthly_revenue["Doanh_thu"],
            mode="lines+markers+text",
            name="Doanh thu (đ)",
            line=dict(color=PRIMARY_COLOR, width=3),
            marker=dict(size=9),
            text=monthly_revenue["Doanh_thu"].map(lambda v: f"{v / 1e6:.1f}M"),
            textposition="top center",
            hovertemplate="Tháng %{x}<br>Doanh thu: %{y:,.0f} đ<extra></extra>",
        )
    )
    fig_trend.update_layout(
        height=390,
        margin=dict(l=10, r=20, t=25, b=20),
        xaxis_title="Tháng",
        yaxis_title="Doanh thu (đ)",
        hovermode="x unified",
    )
    st.plotly_chart(fig_trend, use_container_width=True)

    c_break1, c_break2 = st.columns([2, 1])
    with c_break1:
        breakdown_dim = st.radio(
            "Phân tách cột chồng theo",
            options=["Sàn / Kênh bán", "Nhãn hàng"],
            horizontal=True,
        )
    if breakdown_dim == "Sàn / Kênh bán":
        pivot_plot = monthly_channel
        dim_label = "Sàn"
    else:
        pivot_plot = monthly_brand
        dim_label = "Nhãn hàng"

    value_cols = [c for c in pivot_plot.columns if c != "Tháng"]
    if value_cols:
        melted = pivot_plot.melt(id_vars="Tháng", value_vars=value_cols, var_name=dim_label, value_name="Doanh thu")
        fig_stack = px.bar(
            melted,
            x="Tháng",
            y="Doanh thu",
            color=dim_label,
            barmode="stack",
            title=f"Doanh thu theo tháng và từng {dim_label.lower()}",
            color_discrete_sequence=PALETTE,
            labels={"Doanh thu": "Doanh thu (đ)"},
        )
        fig_stack.update_layout(height=400, margin=dict(l=10, r=10, t=42, b=20))
        st.plotly_chart(fig_stack, use_container_width=True)

    st.markdown("**Bảng số liệu doanh thu theo tháng**")
    monthly_cfg = {
        "Doanh_thu": st.column_config.NumberColumn("Doanh thu (đ)", format="localized"),
        "So_luong": st.column_config.NumberColumn("Số lượng", format="localized"),
        "Tang_truong_MoM_pct": st.column_config.NumberColumn("Tăng trưởng MoM (%)", format="%.2f%%"),
    }
    if has_invoice_col:
        monthly_cfg["So_hoa_don"] = st.column_config.NumberColumn("Số hóa đơn", format="%d")
    st.dataframe(monthly_revenue, use_container_width=True, hide_index=True, column_config=monthly_cfg)

# --- TAB 4: NHẬN XÉT & CẢNH BÁO ---
insights = generate_insights(df, brand_mix, channel_mix, monthly_revenue, top_year, rank_choice)
with tab_insights:
    st.subheader("Nhận xét & cảnh báo tự động")
    for kind, message in insights:
        if kind == "warning":
            st.warning(message, icon="⚠️")
        elif kind == "success":
            st.success(message, icon="✅")
        else:
            st.info(message, icon="ℹ️")

    st.markdown("---")
    st.subheader("Lưu ý về cách đọc kết quả")
    st.markdown(
        """
        - **Top SKU** mặc định xếp theo **tổng số lượng bán** (đồng bộ với notebook); bạn có thể chuyển sang xếp theo **Doanh thu** ở tab *Top SKU bán chạy*.
        - Tỷ trọng doanh thu được tính trên tổng doanh thu của các dòng đang hiển thị sau bộ lọc.
        - Nếu file nguồn có cột **“Sử dụng làm data phân tích”**, ứng dụng mặc định chỉ lấy các dòng được đánh dấu hợp lệ.
        - Ứng dụng không tự suy đoán hóa đơn hoàn/hủy nếu file chưa có quy tắc đánh dấu rõ ràng.
        - Để đánh giá **lợi nhuận thực chất**, cần kết hợp thêm giá vốn, phí sàn, quảng cáo, vận chuyển và chi phí fulfillment.
        """
    )

# --- TAB 5: DỮ LIỆU & XUẤT BÁO CÁO ---
with tab_export:
    st.subheader("Xuất báo cáo tổng hợp")
    include_raw_filtered = st.checkbox(
        "Đính kèm thêm sheet dữ liệu phân tích đã lọc (`Du_lieu_loc` — đã ẩn thông tin cá nhân)",
        value=True,
    )

    excel_bytes = build_excel_report(
        df=df,
        brand_mix=brand_mix,
        channel_mix=channel_mix,
        top_month=top_month,
        top_quarter=top_quarter,
        top_half=top_half,
        top_year=top_year,
        monthly_revenue=monthly_revenue,
        monthly_channel=monthly_channel,
        insights=insights,
        include_filtered_data=include_raw_filtered,
    )

    preview_df = df[
        [
            "_date",
            "_month_period",
            "_quarter_period",
            "_channel",
            "_brand",
            "_sku",
            "_product",
            "_quantity",
            "_revenue",
            "_is_promo",
        ]
    ].rename(
        columns={
            "_date": "Ngày hóa đơn",
            "_month_period": "Tháng",
            "_quarter_period": "Quý",
            "_channel": "Sàn",
            "_brand": "Nhãn hàng",
            "_sku": "Mã SKU",
            "_product": "Tên sản phẩm",
            "_quantity": "Số lượng",
            "_revenue": "Doanh thu thực tế",
            "_is_promo": "Hàng KM",
        }
    )

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            label="📥 Tải báo cáo Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"Bao_cao_Ecommerce_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with d2:
        csv_bytes = preview_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        st.download_button(
            label="📄 Tải dữ liệu phân tích (.csv)",
            data=csv_bytes,
            file_name=f"Du_lieu_Ecommerce_da_loc_{timestamp}.csv",
            mime="text/csv",
            use_container_width=True,
        )

    st.markdown("**Bảng ánh xạ cột đang sử dụng**")
    map_rows = [
        {"Trường dữ liệu": FIELD_LABELS[k], "Cột trong file": col_map.get(k) or "(Không có)"}
        for k in ALL_KEYS
    ]
    st.dataframe(pd.DataFrame(map_rows), use_container_width=True, hide_index=True)

    st.markdown(f"**Xem trước dữ liệu phân tích ({len(preview_df):,} dòng)**")
    st.dataframe(
        preview_df.head(500),
        use_container_width=True,
        hide_index=True,
        column_config={
            "Ngày hóa đơn": st.column_config.DateColumn("Ngày hóa đơn", format="DD/MM/YYYY"),
            "Số lượng": st.column_config.NumberColumn("Số lượng", format="localized"),
            "Doanh thu thực tế": st.column_config.NumberColumn("Doanh thu thực tế (đ)", format="localized"),
        },
    )
    if len(preview_df) > 500:
        st.caption("Đang hiển thị 500 dòng đầu để tăng tốc độ trình duyệt. File tải về chứa đầy đủ dữ liệu.")
