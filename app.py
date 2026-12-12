import io
import os
import base64
import json
from datetime import date, datetime, timedelta

import gspread
import pandas as pd
import requests
import streamlit as st
from google.oauth2.service_account import Credentials
from PIL import Image, ImageDraw, ImageFont, ImageOps

def get_page_icon():
    candidates = [
        os.path.join(os.path.dirname(__file__), "logo.png"),
        os.path.join(os.path.dirname(__file__), "2.png"),
        "logo.png",
        "2.png",
    ]
    for p in candidates:
        if os.path.exists(p):
            try:
                return Image.open(p)
            except Exception:
                return p
    return "📦"

try:
    fav_icon = get_page_icon()
except Exception:
    fav_icon = "📦"

st.set_page_config(page_title="VIFEX OMS - Quản lý đơn hàng", page_icon=fav_icon, layout="wide", initial_sidebar_state="expanded")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

GREEN = "#15503F"
GREEN_BG = "#E2EDE8"
RED = "#D92B2B"
RED_BG = "#FDE8E8"
AMBER = "#D97706"
AMBER_BG = "#FEF3C7"
BLUE = "#2563EB"
BLUE_BG = "#EFF6FF"
PURPLE = "#7C3AED"
PURPLE_BG = "#F5F3FF"
TEAL = "#0D9488"
TEAL_BG = "#CCFBF1"
ORANGE = "#EA580C"
ORANGE_BG = "#FFEDD5"
GRAY_BG = "#F3F4F6"
GRAY_TEXT = "#4B5563"

ORDER_STATUSES = ["Lên đơn", "Gửi kho", "Đang giao", "Đã giao"]
VALID_ORDER_STATUSES = ["Gửi kho", "Đang giao", "Đang giao hàng", "Đã giao", "Đã giao hàng", "Đã nhận hàng"]

PAYMENT_STATUSES = [
    "Chưa thanh toán",
    "Chưa TT - Nháp",
    "Chưa TT - Đã VAT",
    "TT - Chưa VAT",
    "TT - Nháp VAT",
    "TT - không VAT",
    "TT - Đã VAT"
]

VAT_FOLDER_ID = "1HZiL99pNqV31u6Z8q5EqeoyjFJkPJFji"
DEFAULT_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbyLfDcPZIs2QEshLL_uYSQ6-N4CnSbJhmorx3EI_28QZGd1EnNUEF9yrzh3Zx8M3bgqNw/exec"

def safe_str(v):
    if v is None or pd.isna(v):
        return ""
    s = str(v).strip()
    return "" if s.lower() == "nan" else s

def money(v):
    try:
        return f"{float(v):,.0f}đ".replace(",", ".")
    except (TypeError, ValueError):
        return "0đ"

def export_df_to_excel(df_dict):
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            for sheet_name, df in df_dict.items():
                clean_sheet_name = str(sheet_name)[:31]
                df.to_excel(writer, sheet_name=clean_sheet_name, index=False)
                ws = writer.sheets[clean_sheet_name]

                # Freeze dòng tiêu đề trên cùng
                ws.freeze_panes = "A2"

                # Màu sắc nhận diện thương hiệu VIFEX
                header_fill = PatternFill(start_color="15503F", end_color="15503F", fill_type="solid")
                header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
                header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

                row_even_fill = PatternFill(start_color="F8FAF9", end_color="F8FAF9", fill_type="solid")
                row_odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

                border_thin = Side(border_style="thin", color="D1D5DB")
                cell_border = Border(left=border_thin, right=border_thin, top=border_thin, bottom=border_thin)

                font_regular = Font(name="Segoe UI", size=10)
                font_bold = Font(name="Segoe UI", size=10, bold=True)

                # 1. Định dạng hàng tiêu đề
                ws.row_dimensions[1].height = 28
                for col_idx in range(1, len(df.columns) + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = header_align
                    cell.border = cell_border

                # 2. Định dạng dữ liệu từng dòng
                num_rows = len(df)
                for r_idx in range(2, num_rows + 2):
                    ws.row_dimensions[r_idx].height = 21
                    fill_current = row_even_fill if r_idx % 2 == 0 else row_odd_fill
                    for c_idx in range(1, len(df.columns) + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        cell.border = cell_border
                        cell.fill = fill_current
                        cell.font = font_regular
                        col_name = str(df.columns[c_idx - 1])

                        if col_name in ["Mã đơn", "Ngày lên đơn", "Trạng thái thanh toán"]:
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif "Số lượng" in col_name:
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                            try:
                                cell.value = float(cell.value)
                            except (ValueError, TypeError):
                                pass
                            cell.number_format = '#,##0'
                        elif "Tổng tiền" in col_name or "Doanh thu" in col_name:
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                            try:
                                cell.value = float(cell.value)
                            except (ValueError, TypeError):
                                pass
                            cell.number_format = '#,##0 "₫"'
                        else:
                            cell.alignment = Alignment(horizontal="left", vertical="center")

                # 3. Dòng Tổng cộng nổi bật ở cuối bảng
                if num_rows > 0:
                    tot_row = num_rows + 2
                    ws.row_dimensions[tot_row].height = 25
                    tot_fill = PatternFill(start_color="E2EDE8", end_color="E2EDE8", fill_type="solid")
                    double_bottom = Side(border_style="double", color="15503F")
                    top_thin = Side(border_style="thin", color="15503F")
                    tot_border = Border(left=border_thin, right=border_thin, top=top_thin, bottom=double_bottom)

                    for c_idx in range(1, len(df.columns) + 1):
                        c_cell = ws.cell(row=tot_row, column=c_idx)
                        c_cell.fill = tot_fill
                        c_cell.font = font_bold
                        c_cell.border = tot_border
                        col_name = str(df.columns[c_idx - 1])
                        col_letter = get_column_letter(c_idx)

                        if c_idx == 1:
                            c_cell.value = "TỔNG CỘNG"
                            c_cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif "Số lượng" in col_name:
                            c_cell.value = f"=SUM({col_letter}2:{col_letter}{tot_row-1})"
                            c_cell.alignment = Alignment(horizontal="right", vertical="center")
                            c_cell.number_format = '#,##0'
                        elif "Tổng tiền" in col_name or "Doanh thu" in col_name:
                            c_cell.value = f"=SUM({col_letter}2:{col_letter}{tot_row-1})"
                            c_cell.alignment = Alignment(horizontal="right", vertical="center")
                            c_cell.number_format = '#,##0 "₫"'

                # 4. Tự động co giãn vừa vặn độ rộng cột (Auto-fit width)
                for c_idx in range(1, len(df.columns) + 1):
                    col_letter = get_column_letter(c_idx)
                    max_len = 0
                    for cell in ws[col_letter]:
                        val_str = str(cell.value or "")
                        if str(val_str).startswith("="):
                            val_str = "123,456,789 ₫"
                        max_len = max(max_len, len(val_str))
                    ws.column_dimensions[col_letter].width = min(max(max_len + 5, 14), 55)

        return output.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "xlsx"
    except Exception as e:
        first_df = list(df_dict.values())[0] if df_dict else pd.DataFrame()
        csv_bytes = first_df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
        return csv_bytes, "text/csv", "csv"

def normalize_image_url(url):
    u = safe_str(url)
    if not u:
        return ""
    import re
    m1 = re.search(r"/file/d/([a-zA-Z0-9_-]+)", u)
    if m1:
        return f"https://drive.google.com/thumbnail?id={m1.group(1)}&sz=w400"
    m2 = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", u)
    if m2 and "drive.google.com" in u:
        return f"https://drive.google.com/thumbnail?id={m2.group(1)}&sz=w400"
    return u

DEFAULT_DRIVE_IMAGES_FOLDER_ID = "10hO1gbL4z_AExVFIU6017asQgLswUuCK"

def get_drive_images_folder_id():
    try:
        fid = st.secrets.get("IMAGES_FOLDER_ID", "").strip()
        if fid:
            return fid
    except Exception:
        pass
    return DEFAULT_DRIVE_IMAGES_FOLDER_ID

@st.cache_data(ttl=600)
def build_drive_image_index():
    """Quét thư mục ảnh trên Google Drive (APP/images) và lập chỉ mục fileId theo Ma_SP."""
    index = {}
    fid = get_drive_images_folder_id()
    if not fid:
        return index
    try:
        creds = get_credentials()
        from googleapiclient.discovery import build
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        q = f"'{fid}' in parents and trashed = false"
        page_token = None
        while True:
            resp = service.files().list(
                q=q,
                spaces="drive",
                fields="nextPageToken, files(id, name, mimeType)",
                pageSize=200,
                pageToken=page_token
            ).execute()
            for f_item in resp.get("files", []):
                fname = safe_str(f_item.get("name"))
                file_id = safe_str(f_item.get("id"))
                if fname and file_id:
                    stem, ext = os.path.splitext(fname)
                    if ext.lower() in {".png", ".jpg", ".jpeg", ".webp", ".gif", ""}:
                        key = stem.strip().upper()
                        if key and key not in index:
                            index[key] = file_id
            page_token = resp.get("nextPageToken")
            if not page_token:
                break
    except Exception:
        pass
    return index

@st.cache_data(ttl=300)
def build_local_image_index():
    """Quét thư mục images/ cục bộ (nếu có) và lập chỉ mục ảnh theo Ma_SP."""
    index = {}
    allowed_exts = {".png", ".jpg", ".jpeg", ".webp", ".gif"}
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    candidate_dirs = [
        os.path.join(base_dir, "images"),
        "images",
    ]
    for folder in candidate_dirs:
        if os.path.isdir(folder):
            for fname in os.listdir(folder):
                stem, ext = os.path.splitext(fname)
                if ext.lower() in allowed_exts:
                    key = stem.strip().upper()
                    if key not in index:
                        index[key] = os.path.join(folder, fname)
    return index

@st.cache_data(ttl=600)
def _download_drive_image_bytes(file_id):
    if not file_id:
        return b""
    try:
        creds = get_credentials()
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseDownload
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        request = service.files().get_media(fileId=file_id)
        fh = io.BytesIO()
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()
        return fh.getvalue()
    except Exception:
        pass
    try:
        r = requests.get(f"https://drive.google.com/thumbnail?id={file_id}&sz=w400", timeout=15)
        if r.status_code == 200 and r.content:
            return r.content
    except Exception:
        pass
    return b""

@st.cache_data(ttl=600)
def get_local_product_image_data_uri(ma_sp):
    """Lấy ảnh sản phẩm theo Ma_SP từ thư mục cục bộ images/ hoặc Google Drive APP/images -> data URI."""
    key = safe_str(ma_sp).upper()
    if not key:
        return ""
    img_path = build_local_image_index().get(key)
    if img_path and os.path.exists(img_path):
        ext = os.path.splitext(img_path)[1].lower()
        mime_map = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".webp": "image/webp",
            ".gif": "image/gif",
        }
        mime = mime_map.get(ext, "image/png")
        try:
            with open(img_path, "rb") as img_f:
                b64 = base64.b64encode(img_f.read()).decode()
            return f"data:{mime};base64,{b64}"
        except Exception:
            return ""

    drive_fid = build_drive_image_index().get(key)
    if drive_fid:
        raw_bytes = _download_drive_image_bytes(drive_fid)
        if raw_bytes:
            b64 = base64.b64encode(raw_bytes).decode()
            return f"data:image/png;base64,{b64}"
    return ""

def get_local_product_pil_image(ma_sp, size=(44, 44), radius=6):
    """Đọc ảnh sản phẩm theo Ma_SP từ thư mục cục bộ hoặc Google Drive (giữ tỷ lệ gốc, sắc nét)."""
    key = safe_str(ma_sp).upper()
    if not key:
        return None
    try:
        resample = getattr(Image, "Resampling", Image).LANCZOS
        im = None
        img_path = build_local_image_index().get(key)
        if img_path and os.path.exists(img_path):
            im = Image.open(img_path).convert("RGBA")
        else:
            drive_fid = build_drive_image_index().get(key)
            if drive_fid:
                raw_bytes = _download_drive_image_bytes(drive_fid)
                if raw_bytes:
                    im = Image.open(io.BytesIO(raw_bytes)).convert("RGBA")
        if im is None:
            return None
        # Nếu kích thước lớn (>= 120px), giữ nguyên tỷ lệ gốc (không cắt méo hoặc nén nhỏ) để in/xuất báo giá sắc nét
        if size[0] >= 120 or size[1] >= 120:
            im.thumbnail(size, resample)
            return im
        im = ImageOps.fit(im, size, method=resample)
        if radius > 0:
            mask = Image.new("L", size, 0)
            md = ImageDraw.Draw(mask)
            md.rounded_rectangle([0, 0, size[0] - 1, size[1] - 1], radius=radius, fill=255)
            out = Image.new("RGBA", size, (255, 255, 255, 0))
            out.paste(im, (0, 0), mask)
            return out
        return im
    except Exception:
        return None

@st.cache_data(ttl=3600)
def get_logo_base64():
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    candidates = ["logo.png", "2.png", os.path.join(base_dir, "logo.png"), os.path.join(base_dir, "2.png")]
    for p in candidates:
        if os.path.exists(p):
            with open(p, "rb") as img_f:
                return base64.b64encode(img_f.read()).decode()
    return None

@st.cache_resource
def get_qr_bank_image():
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    candidates = ["qr_bank.png", "qr.png", os.path.join(base_dir, "qr_bank.png"), os.path.join(base_dir, "qr.png")]
    for p in candidates:
        if os.path.exists(p):
            try:
                return Image.open(p).convert("RGBA")
            except Exception:
                pass
    return None

st.markdown("""
<style>
/* === VIFEX CLEAN MODERN FINTECH / SAAS THEME (XANH LÁ #15503F • ĐỎ #D92B2B • TRẮNG #FFFFFF) === */
:root {
    --v-green: #15503F;
    --v-green-dark: #0E3B2E;
    --v-green-soft: #EBF5F0;
    --v-red: #D92B2B;
    --v-red-soft: #FEF2F2;
    --v-bg: #F8FAFC;
    --v-card: #FFFFFF;
    --v-border: #EAEEF4;
    --v-text: #0F172A;
    --v-muted: #64748B;
}

.stApp {
    background-color: var(--v-bg) !important;
    color: var(--v-text) !important;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
}

header[data-testid="stHeader"] {
    background-color: transparent !important;
    z-index: 1 !important;
}

.block-container {
    max-width: 1220px !important;
    padding-top: 1.8rem !important;
    padding-left: 1.8rem !important;
    padding-right: 1.8rem !important;
    padding-bottom: 2.5rem !important;
}

/* === SIDEBAR TỐI GIẢN, GỌN GÀNG === */
section[data-testid="stSidebar"] {
    background-color: #FFFFFF !important;
    border-right: 1px solid var(--v-border) !important;
    min-width: 220px !important;
    max-width: 235px !important;
}
section[data-testid="stSidebar"] > div:first-child {
    padding-top: 1.1rem !important;
    padding-left: 0.85rem !important;
    padding-right: 0.85rem !important;
}
.sb-brand {
    display: flex;
    align-items: center;
    gap: 10px;
    padding: 4px 4px 14px 4px;
    border-bottom: 1px solid var(--v-border);
    margin-bottom: 12px;
}
.sb-brand-logo {
    width: 36px;
    height: 36px;
    border-radius: 10px;
    background: var(--v-green-soft);
    border: 1px solid #C6DDD4;
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 4px;
}
.sb-brand-logo img { max-width: 100%; max-height: 100%; object-fit: contain; }
.sb-brand-title { font-size: 15.5px; font-weight: 800; color: var(--v-green); line-height: 1.1; }
.sb-brand-sub { font-size: 11px; color: var(--v-muted); font-weight: 500; margin-top: 2px; }

section[data-testid="stSidebar"] button[kind="secondary"] {
    background: transparent !important;
    border: 1px solid transparent !important;
    color: #475569 !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    justify-content: flex-start !important;
    padding: 8px 12px !important;
    box-shadow: none !important;
}
section[data-testid="stSidebar"] button[kind="secondary"]:hover {
    background: #F4F7F6 !important;
    color: var(--v-green) !important;
}
section[data-testid="stSidebar"] button[kind="primary"] {
    background: var(--v-green-soft) !important;
    border: 1px solid #CDE2D8 !important;
    color: var(--v-green) !important;
    border-radius: 10px !important;
    font-weight: 700 !important;
    justify-content: flex-start !important;
    padding: 8px 12px !important;
    box-shadow: none !important;
}
.sb-user-card {
    margin-top: 16px;
    padding: 10px 12px;
    background: #F8FAFC;
    border: 1px solid var(--v-border);
    border-radius: 12px;
    display: flex;
    align-items: center;
    gap: 10px;
}
.sb-avatar {
    width: 32px;
    height: 32px;
    border-radius: 50%;
    background: var(--v-green);
    color: #FFFFFF;
    font-weight: 800;
    font-size: 13px;
    display: flex;
    align-items: center;
    justify-content: center;
}
.sb-user-name { font-size: 13px; font-weight: 700; color: #0F172A; line-height: 1.2; }
.sb-user-role { font-size: 11px; color: var(--v-muted); }

/* === CĂN LỀ & KHOẢNG CÁCH TINH TẾ, GỌN GÀNG === */
div[data-testid="stVerticalBlock"] { gap: 0.42rem !important; }
div[data-testid="stWidgetLabel"] { margin-bottom: 2px !important; min-height: unset !important; }
div[data-testid="stWidgetLabel"] p { font-size: 12px !important; font-weight: 600 !important; color: #374151 !important; }

div[data-testid="stVerticalBlockBorderWrapper"] {
    margin-bottom: 0 !important;
    border-radius: 12px !important;
    background: var(--v-card) !important;
    border: 1px solid var(--v-border) !important;
    box-shadow: 0 1px 2px rgba(15, 23, 42, 0.025) !important;
    padding: 10px 14px !important;
}

/* === HERO BANNER GLASSMORPHISM (PHONG CÁCH NEXABANK - MÀU VIFEX) === */
div[class*="st-key-nexa_hero_box"] {
    background: linear-gradient(125deg, #E7F5EE 0%, #D3ECE0 52%, #FCEEEE 100%) !important;
    border: 1px solid #D5E8DF !important;
    border-radius: 20px !important;
    padding: 18px 22px 14px 22px !important;
    margin-bottom: 12px !important;
}
.nexa-hero-top {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    margin-bottom: 6px;
}
.nexa-hero-label {
    font-size: 13px;
    font-weight: 600;
    color: #334155;
    margin-bottom: 4px;
}
.nexa-hero-balance {
    font-size: 32px;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.8px;
    line-height: 1.1;
}
.nexa-hero-sub {
    font-size: 12.5px;
    color: #475569;
    margin-top: 4px;
}
.nexa-glass-card {
    background: rgba(255, 255, 255, 0.76);
    backdrop-filter: blur(10px);
    -webkit-backdrop-filter: blur(10px);
    border: 1.5px solid rgba(255, 255, 255, 0.92);
    border-radius: 14px;
    padding: 12px 14px;
    min-height: 76px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    box-shadow: 0 2px 10px rgba(21, 80, 63, 0.04);
    transition: transform 0.15s ease, box-shadow 0.15s ease, border-color 0.15s ease;
}
.nexa-glass-card.active-green {
    background: rgba(255, 255, 255, 0.96);
    border: 2px solid #15503F;
    box-shadow: 0 4px 14px rgba(21, 80, 63, 0.18);
}
.nexa-glass-card.active-red {
    background: rgba(255, 255, 255, 0.96);
    border: 2px solid #D92B2B;
    box-shadow: 0 4px 14px rgba(217, 43, 43, 0.18);
}
div[class*="st-key-btn_hero_kpi_"] {
    margin-top: -78px !important;
    opacity: 0 !important;
    position: relative;
    z-index: 5;
}
div[class*="st-key-btn_hero_kpi_"] button {
    height: 76px !important;
    min-height: 76px !important;
    width: 100% !important;
    cursor: pointer !important;
}
.nexa-glass-title {
    font-size: 12px;
    font-weight: 600;
    color: #475569;
    margin-bottom: 6px;
}
.nexa-glass-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
}
.nexa-glass-val {
    font-size: 19px;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.3px;
}
.nexa-pill-g {
    background: #E2F3EB;
    color: #15503F;
    font-size: 11px;
    font-weight: 700;
    padding: 2px 7px;
    border-radius: 6px;
}
.nexa-pill-r {
    background: #FEE2E2;
    color: #D92B2B;
    font-size: 11px;
    font-weight: 700;
    padding: 2px 7px;
    border-radius: 6px;
}

/* === HEADER TRANG CON === */
.saas-page-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 8px;
    padding: 2px 0;
}
.saas-page-title {
    font-size: 22px;
    font-weight: 800;
    color: #0F172A;
    letter-spacing: -0.4px;
    line-height: 1.2;
}
.saas-page-sub { font-size: 13px; color: var(--v-muted); margin-top: 2px; }
.saas-brand-dot {
    display: inline-block;
    width: 8px;
    height: 8px;
    border-radius: 50%;
    background: var(--v-red);
    margin-right: 7px;
    vertical-align: middle;
}

/* === NÚT TIẾN ĐỘ VẬN HÀNH & THANH TOÁN GRADIENT MƯỢT MÀ === */
div[class*="st-key-home_order_grid"] button,
div[class*="st-key-home_pay_grid"] button {
    border-radius: 12px !important;
    font-weight: 700 !important;
    font-size: 13px !important;
    min-height: 46px !important;
    padding: 8px 14px !important;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04) !important;
    transition: transform 0.16s ease, box-shadow 0.16s ease, filter 0.16s ease !important;
}
div[class*="st-key-home_order_grid"] button:hover,
div[class*="st-key-home_pay_grid"] button:hover {
    transform: translateY(-1px) !important;
    box-shadow: 0 4px 12px rgba(15, 23, 42, 0.09) !important;
    filter: brightness(0.98) !important;
}

/* 1. Tiến độ vận hành: Lên đơn -> Gửi kho -> Đang giao -> Đã giao */
div[class*="st-key-o_len_don"] button[kind="secondary"] {
    background: linear-gradient(135deg, #EFF6FF 0%, #DBEAFE 100%) !important;
    border: 1px solid #BFDBFE !important; color: #1D4ED8 !important;
}
div[class*="st-key-o_len_don"] button[kind="primary"] {
    background: linear-gradient(135deg, #3B82F6 0%, #1D4ED8 100%) !important;
    border: 1px solid #1D4ED8 !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(29, 78, 216, 0.25) !important;
}

div[class*="st-key-o_gui_kho"] button[kind="secondary"] {
    background: linear-gradient(135deg, #F5F3FF 0%, #EDE9FE 100%) !important;
    border: 1px solid #DDD6FE !important; color: #6D28D9 !important;
}
div[class*="st-key-o_gui_kho"] button[kind="primary"] {
    background: linear-gradient(135deg, #8B5CF6 0%, #6D28D9 100%) !important;
    border: 1px solid #6D28D9 !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(109, 40, 217, 0.25) !important;
}

div[class*="st-key-o_dang_giao"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%) !important;
    border: 1px solid #FDE68A !important; color: #B45309 !important;
}
div[class*="st-key-o_dang_giao"] button[kind="primary"] {
    background: linear-gradient(135deg, #F59E0B 0%, #D97706 100%) !important;
    border: 1px solid #D97706 !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(217, 119, 6, 0.25) !important;
}

div[class*="st-key-o_da_giao"] button[kind="secondary"] {
    background: linear-gradient(135deg, #ECFDF5 0%, #D1FAE5 100%) !important;
    border: 1px solid #A7F3D0 !important; color: #15503F !important;
}
div[class*="st-key-o_da_giao"] button[kind="primary"] {
    background: linear-gradient(135deg, #1E755B 0%, #15503F 100%) !important;
    border: 1px solid #15503F !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(21, 80, 63, 0.28) !important;
}

/* 2. Thanh toán & Hóa đơn VAT: Đỏ công nợ -> Cam/Vàng xử lý VAT -> Xanh ngọc/Xanh lá hoàn tất */
div[class*="st-key-p_chua_tt_0"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FFF1F2 0%, #FFE4E6 100%) !important;
    border: 1px solid #FECDD3 !important; color: #BE123C !important;
}
div[class*="st-key-p_chua_tt_0"] button[kind="primary"] {
    background: linear-gradient(135deg, #F43F5E 0%, #BE123C 100%) !important;
    border: 1px solid #BE123C !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(190, 18, 60, 0.25) !important;
}

div[class*="st-key-p_chua_tt_1"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FEF2F2 0%, #FEE2E2 100%) !important;
    border: 1px solid #FECACA !important; color: #B91C1C !important;
}
div[class*="st-key-p_chua_tt_1"] button[kind="primary"] {
    background: linear-gradient(135deg, #EF4444 0%, #B91C1C 100%) !important;
    border: 1px solid #B91C1C !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(185, 28, 28, 0.25) !important;
}

div[class*="st-key-p_chua_tt_2"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FDF2F8 0%, #FCE7F3 100%) !important;
    border: 1px solid #FBCFE8 !important; color: #BE185D !important;
}
div[class*="st-key-p_chua_tt_2"] button[kind="primary"] {
    background: linear-gradient(135deg, #EC4899 0%, #BE185D 100%) !important;
    border: 1px solid #BE185D !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(190, 24, 93, 0.25) !important;
}

div[class*="st-key-p_tt_3"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FFFBEB 0%, #FEF3C7 100%) !important;
    border: 1px solid #FDE68A !important; color: #B45309 !important;
}
div[class*="st-key-p_tt_3"] button[kind="primary"] {
    background: linear-gradient(135deg, #F59E0B 0%, #D97706 100%) !important;
    border: 1px solid #D97706 !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(217, 119, 6, 0.25) !important;
}

div[class*="st-key-p_tt_4"] button[kind="secondary"] {
    background: linear-gradient(135deg, #FFF7ED 0%, #FFEDD5 100%) !important;
    border: 1px solid #FED7AA !important; color: #C2410C !important;
}
div[class*="st-key-p_tt_4"] button[kind="primary"] {
    background: linear-gradient(135deg, #F97316 0%, #EA580C 100%) !important;
    border: 1px solid #EA580C !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(234, 88, 12, 0.25) !important;
}

div[class*="st-key-p_tt_5"] button[kind="secondary"] {
    background: linear-gradient(135deg, #F0FDFA 0%, #CCFBF1 100%) !important;
    border: 1px solid #99F6E4 !important; color: #0F766E !important;
}
div[class*="st-key-p_tt_5"] button[kind="primary"] {
    background: linear-gradient(135deg, #14B8A6 0%, #0D9488 100%) !important;
    border: 1px solid #0D9488 !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(13, 148, 136, 0.25) !important;
}

div[class*="st-key-p_tt_6"] button[kind="secondary"] {
    background: linear-gradient(135deg, #EBF5F0 0%, #CFEADF 100%) !important;
    border: 1px solid #9FD3BE !important; color: #15503F !important;
}
div[class*="st-key-p_tt_6"] button[kind="primary"] {
    background: linear-gradient(135deg, #1E755B 0%, #15503F 100%) !important;
    border: 1px solid #15503F !important; color: #FFFFFF !important;
    box-shadow: 0 4px 12px rgba(21, 80, 63, 0.28) !important;
}

/* === NÚT BẤM CHUNG TINH GỌN === */
button[kind="primary"] {
    background-color: var(--v-green) !important;
    border-color: var(--v-green) !important;
    color: #FFFFFF !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 13px !important;
    min-height: 34px !important;
    padding: 4px 12px !important;
}
button[kind="primary"]:hover {
    background-color: var(--v-green-dark) !important;
    border-color: var(--v-green-dark) !important;
}
button[kind="secondary"] {
    background-color: #FFFFFF !important;
    border: 1px solid #DCE3EA !important;
    color: #1E293B !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 13px !important;
    min-height: 34px !important;
    padding: 4px 12px !important;
}
button[kind="secondary"]:hover {
    border-color: var(--v-green) !important;
    color: var(--v-green) !important;
    background-color: var(--v-green-soft) !important;
}
div[class*="st-key-btn_submit_order"] button {
    min-height: 36px !important;
    padding: 6px 14px !important;
    font-size: 13px !important;
}
div[class*="st-key-btn_header_new_order"] button {
    min-height: 38px !important;
    font-weight: 700 !important;
    background-color: var(--v-red) !important;
    border-color: var(--v-red) !important;
    color: #FFFFFF !important;
    border-radius: 10px !important;
    box-shadow: 0 3px 10px rgba(217, 43, 43, 0.2) !important;
}
div[class*="st-key-btn_submit_order"] button:hover,
div[class*="st-key-btn_header_new_order"] button:hover {
    background-color: #B91C1C !important;
    border-color: #B91C1C !important;
}

/* Input, Selectbox, Expander, Dataframe - Ép nền trắng sạch, không bị ám xanh từ config.toml */
div[data-baseweb="select"] > div,
div[data-baseweb="select"] > div > div,
div[data-baseweb="input"],
div[data-baseweb="input"] > div,
div[data-baseweb="base-input"],
div[data-baseweb="base-input"] > input,
div[data-testid="stDateInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stTextInput"] input {
    border-radius: 10px !important;
    background-color: #FFFFFF !important;
    border-color: #E2E8F0 !important;
    color: #0F172A !important;
}
div[data-testid="stNumberInput"] button {
    background-color: #FFFFFF !important;
    border-color: #E2E8F0 !important;
    color: #0F172A !important;
}
div[data-testid="stExpander"] {
    background: #FFFFFF !important;
    border: 1px solid var(--v-border) !important;
    border-radius: 16px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03) !important;
    overflow: hidden !important;
}
div[data-testid="stDataFrame"] {
    border: 1px solid var(--v-border) !important;
    border-radius: 12px !important;
    overflow: hidden !important;
    background: #FFFFFF !important;
}

/* === THẺ GAUGE BÁN NGUYỆT (GIỐNG SPENDING LIMIT TRONG MẪU) === */
.nexa-gauge-wrap {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 16px;
}
.nexa-gauge-left { flex: 1; }
.nexa-gauge-title { font-size: 13px; font-weight: 600; color: #475569; }
.nexa-gauge-pct { font-size: 32px; font-weight: 800; color: #0F172A; line-height: 1.1; margin: 4px 0; }
.nexa-gauge-sub { font-size: 12px; color: #64748B; }
.nexa-gauge-legend {
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    margin-top: 10px;
    font-size: 11.5px;
    color: #475569;
}
.nexa-dot { display: inline-block; width: 8px; height: 8px; border-radius: 50%; margin-right: 4px; }

/* === DÒNG ĐƠN HÀNG GỌN GÀNG, TINH TẾ === */
.tx-row-divider {
    border-top: 1px solid #F1F5F9;
    margin: 4px 0;
}
.order-code-compact { font-weight: 700; font-size: 13.5px; color: #0F172A; line-height: 1.25; }
.order-cust-compact { font-size: 12px; color: #64748B; line-height: 1.25; margin-top: 1px; }
.order-value-compact { font-weight: 800; color: var(--v-green); font-size: 13.5px; line-height: 1.25; }
.badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 10.5px; font-weight: 600; text-align: center; line-height: 1.3; }

.metric-box {
    background: #FFFFFF;
    border: 1px solid var(--v-border);
    border-top: 3.5px solid var(--v-green);
    border-radius: 14px;
    padding: 12px 16px;
}
.metric-label { font-size: 12px; color: #64748B; font-weight: 600; text-transform: uppercase; }
.metric-value { font-size: 21px; font-weight: 800; margin-top: 4px; }
.quick-order-card {
    background-color: #F8FAF9;
    border: 1px solid #DCE9E3;
    border-left: 4px solid var(--v-green);
    border-radius: 10px;
    padding: 12px 16px;
    font-size: 13.5px;
    line-height: 1.65;
    margin-bottom: 6px;
}
.quick-order-card .label { font-weight: 700; color: #1E293B; min-width: 105px; display: inline-block; }
.sale-pill {
    background-color: var(--v-green-soft);
    border: 1px solid #C6DDD4;
    border-radius: 10px;
    padding: 0 12px;
    height: 40px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-size: 13px;
    color: var(--v-green);
    margin-top: 22px;
}
.sp-flex-card {
    display: flex;
    align-items: center;
    gap: 10px;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 6px 10px;
    margin: 2px 0 4px 0;
}
.sp-thumb {
    width: 44px;
    height: 44px;
    min-width: 44px;
    border-radius: 7px;
    border: 1px solid #E2E8F0;
    overflow: hidden;
    background: #FFFFFF;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 24px;
}
.sp-thumb img { width: 100%; height: 100%; object-fit: cover; }
.sp-meta { font-size: 12.5px; color: #475569; line-height: 1.45; }
.order-live-total-card {
    background-color: #FFFFFF;
    border: 1.5px solid var(--v-green);
    border-left: 5px solid var(--v-red);
    border-radius: 10px;
    padding: 8px 14px;
    min-height: 46px;
    display: flex;
    justify-content: space-between;
    align-items: center;
}
.order-live-total-title { font-size: 13px; font-weight: 700; color: var(--v-green); }
.order-live-total-value { font-size: 20px; font-weight: 800; color: var(--v-red); }
.card-wrapper {
    background: #FFFFFF !important;
    border-radius: 14px !important;
    padding: 12px 14px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.03);
}

/* === MOBILE RESPONSIVE === */
@media (max-width: 768px) {
    .block-container {
        padding-top: 3.2rem !important;
        padding-left: 0.75rem !important;
        padding-right: 0.75rem !important;
    }
    div[class*="st-key-nexa_hero_box"] { padding: 14px 14px 10px 14px !important; }
    div[class*="st-key-hero_kpi_grid"] div[data-testid="stHorizontalBlock"] {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
        gap: 8px !important;
    }
    div[class*="st-key-hero_kpi_grid"] div[data-testid="stColumn"] {
        width: 100% !important;
        min-width: 0 !important;
    }
    .nexa-hero-balance { font-size: 24px !important; }
    .nexa-gauge-wrap { flex-direction: column; align-items: flex-start; }
    div[class*="st-key-home_order_grid"] div[data-testid="stHorizontalBlock"],
    div[class*="st-key-home_pay_grid"] div[data-testid="stHorizontalBlock"] {
        display: grid !important;
        grid-template-columns: repeat(2, 1fr) !important;
        gap: 8px !important;
    }
    div[class*="st-key-home_order_grid"] div[data-testid="stColumn"],
    div[class*="st-key-home_pay_grid"] div[data-testid="stColumn"] {
        width: 100% !important;
        min-width: 0 !important;
    }
    .sale-pill { margin-top: 4px !important; }
}
</style>
""", unsafe_allow_html=True)

def banner(title, subtitle=None, highlight_text=None, show_new_btn=False):
    main_text = highlight_text if highlight_text else title
    sub_text = subtitle if subtitle else "Hệ thống quản lý vận hành & phân phối VIFEX"
    if show_new_btn:
        ch_l, ch_r = st.columns([3.2, 1.0])
        ch_l.markdown(
            f'<div class="saas-page-header"><div>'
            f'<div class="saas-page-title"><span class="saas-brand-dot"></span>{main_text}</div>'
            f'<div class="saas-page-sub">{sub_text}</div>'
            f'</div></div>',
            unsafe_allow_html=True
        )
        with ch_r:
            with st.container(key="btn_header_new_order"):
                if st.button("➕ Tạo đơn mới", key="top_cta_new", use_container_width=True):
                    st.session_state.nav = "Lên đơn"
                    st.rerun()
    else:
        st.markdown(
            f'<div class="saas-page-header"><div>'
            f'<div class="saas-page-title"><span class="saas-brand-dot"></span>{main_text}</div>'
            f'<div class="saas-page-sub">{sub_text}</div>'
            f'</div></div>',
            unsafe_allow_html=True
        )

def order_status_badge_html(status):
    s = safe_str(status).lower()
    if "lên đơn" in s: return '<span class="badge" style="background:#EEF6FF;color:#1D4ED8;">Lên đơn</span>'
    if "gửi kho" in s: return '<span class="badge" style="background:#F5EEFF;color:#7C3AED;">Gửi kho</span>'
    if any(k in s for k in ["đang giao", "giao hàng"]): return '<span class="badge" style="background:#FFF6DA;color:#D97706;">Đang giao</span>'
    if any(k in s for k in ["đã giao", "đã nhận"]): return '<span class="badge" style="background:#E6F4EA;color:#065F46;">Đã giao</span>'
    return f'<span class="badge" style="background:{GRAY_BG};color:{GRAY_TEXT}">{status}</span>'

def payment_status_badge_html(status):
    s = safe_str(status).lower()
    if "chưa tt - nháp" in s: return '<span class="badge" style="background:#FFF1F2;color:#BE123C;">Chưa TT - Nháp</span>'
    if "đã vat" in s and "chưa" in s: return '<span class="badge" style="background:#FDF2F8;color:#DB2777;">Chưa TT - Đã VAT</span>'
    if "tt - chưa vat" in s: return '<span class="badge" style="background:#FEF3C7;color:#D97706;">TT - Chưa VAT</span>'
    if "tt - nháp vat" in s: return '<span class="badge" style="background:#FFF0E5;color:#EA580C;">TT - Nháp VAT</span>'
    if "không vat" in s: return '<span class="badge" style="background:#DCFAF4;color:#0D9488;">TT - không VAT</span>'
    if "tt - đã vat" in s: return '<span class="badge" style="background:#E5F0EC;color:#2D6A4F;">TT - Đã VAT</span>'
    if any(k in s for k in ["chưa thanh toán", "chưa tt"]): return '<span class="badge" style="background:#FFEBEF;color:#E11D48;">Chưa TT</span>'
    return f'<span class="badge" style="background:{GRAY_BG};color:{GRAY_TEXT}">{status}</span>'

@st.cache_resource
def get_credentials():
    return Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=SCOPES)

@st.cache_resource
def get_client():
    return gspread.authorize(get_credentials())

@st.cache_resource
def get_spreadsheet():
    return get_client().open_by_key(st.secrets["SPREADSHEET_ID"])

def serial_to_date(v):
    if v is None or v == "": return None
    try:
        if isinstance(v, str): return pd.to_datetime(v, errors="coerce").date()
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))).date()
    except Exception: return None

def build_time_filter_options(dt_series):
    """Tạo danh sách lọc thời gian gồm: Tất cả, Tháng, Quý, Năm (sắp xếp mới nhất trước)."""
    opts = ["Tất cả thời gian"]
    valid_dt = pd.to_datetime(dt_series, errors="coerce").dropna()
    if valid_dt.empty:
        return opts
    for m in valid_dt.dt.to_period("M").drop_duplicates().sort_values(ascending=False):
        opts.append(f"Tháng {m.month:02d}/{m.year}")
    for q in valid_dt.dt.to_period("Q").drop_duplicates().sort_values(ascending=False):
        opts.append(f"Quý {q.quarter}/{q.year}")
    for y in valid_dt.dt.year.drop_duplicates().sort_values(ascending=False):
        y_str = f"Năm {int(y)}"
        if y_str not in opts:
            opts.append(y_str)
    return opts

def apply_time_filter_df(df, dt_series, sel_time):
    """Lọc DataFrame theo lựa chọn Tất cả / Tháng / Quý / Năm."""
    if df.empty or not sel_time or sel_time == "Tất cả thời gian":
        return df
    dt_s = pd.to_datetime(dt_series, errors="coerce")
    if sel_time.startswith("Tháng "):
        m_val, y_val = map(int, sel_time.replace("Tháng ", "").strip().split("/"))
        return df[(dt_s.dt.month == m_val) & (dt_s.dt.year == y_val)]
    if sel_time.startswith("Quý "):
        q_val, y_val = map(int, sel_time.replace("Quý ", "").strip().split("/"))
        return df[(dt_s.dt.quarter == q_val) & (dt_s.dt.year == y_val)]
    if sel_time.startswith("Năm "):
        y_val = int(sel_time.replace("Năm ", "").strip())
        return df[dt_s.dt.year == y_val]
    return df

def get_year_and_region_options(dt_series, kh_df):
    valid_dt = pd.to_datetime(dt_series, errors="coerce").dropna()
    years = sorted(valid_dt.dt.year.dropna().astype(int).unique().tolist(), reverse=True) if not valid_dt.empty else []
    year_opts = ["Tất cả năm"] + [str(y) for y in years]
    if kh_df is not None and not kh_df.empty and "Khu_vuc" in kh_df.columns:
        kvs = sorted([str(x).strip() for x in kh_df["Khu_vuc"].dropna().unique() if str(x).strip()])
    else:
        kvs = []
    kv_opts = ["Tất cả khu vực"] + kvs
    return year_opts, kv_opts

def apply_structured_period_and_region(df, dt_series, kh_df, sel_year, sel_mode, sel_sub, sel_kv):
    """Lọc DataFrame theo Chọn Năm, Xem chu kỳ theo (Tháng/Quý), Chọn Tháng/Quý và Khu vực doanh số."""
    out = df.copy()
    if out.empty:
        return out
    dt_s = pd.to_datetime(dt_series.loc[out.index], errors="coerce")
    if sel_year and sel_year != "Tất cả năm":
        out = out[dt_s.dt.year == int(sel_year)]
        dt_s = dt_s.loc[out.index]
    if sel_sub and sel_sub != "Tất cả (mặc định)" and not out.empty:
        if sel_mode == "Theo Tháng" and sel_sub.startswith("Tháng "):
            m_val = int(sel_sub.replace("Tháng ", "").strip())
            out = out[dt_s.dt.month == m_val]
        elif sel_mode == "Theo Quý" and sel_sub.startswith("Quý "):
            q_val = int(sel_sub.replace("Quý ", "").strip())
            out = out[dt_s.dt.quarter == q_val]
    if sel_kv and sel_kv != "Tất cả khu vực" and not out.empty and kh_df is not None and "Khu_vuc" in kh_df.columns:
        kv_kh_ids = kh_df[kh_df["Khu_vuc"].astype(str).str.strip() == sel_kv]["Ma_KH"].astype(str).str.strip().tolist()
        out = out[out["Ma_KH"].astype(str).str.strip().isin(kv_kh_ids)]
    return out

def format_period_label(sel_year, sel_mode, sel_sub, sel_kv):
    parts = []
    if sel_sub and sel_sub != "Tất cả (mặc định)":
        parts.append(sel_sub)
    if sel_year and sel_year != "Tất cả năm":
        parts.append(f"Năm {sel_year}")
    if sel_kv and sel_kv != "Tất cả khu vực":
        parts.append(sel_kv)
    return " • ".join(parts) if parts else "toàn hệ thống"

SHEET_NAMES = ["San_pham", "Khach_hang", "Nhan_vien", "Lich_su_gia", "Don_hang", "Chi_tiet_don_hang", "Hoa_don_VAT"]

def read_all_sheets_batch(names):
    sh = get_spreadsheet()
    existing_titles = {ws.title for ws in sh.worksheets()}
    valid_names = [n for n in names if n in existing_titles]
    ranges = [f"{n}!A:Z" for n in valid_names]
    resp = sh.values_batch_get(ranges, params={"valueRenderOption": "UNFORMATTED_VALUE"}) if ranges else {"valueRanges": []}
    vr_map = {n: vr for n, vr in zip(valid_names, resp.get("valueRanges", []))}
    result = {}
    for n in names:
        vr = vr_map.get(n, {})
        values = vr.get("values", [])
        if not values:
            result[n] = pd.DataFrame()
            continue
        header = [str(c).strip() if c is not None else "" for c in values[0]]
        if n == "Khach_hang" and (not header or header[0] in ["0", "", "none"]):
            header[0] = "Ma_KH"
        rows = values[1:]
        rows = [r + [None] * (len(header) - len(r)) for r in rows]
        df = pd.DataFrame(rows, columns=header)
        df = df.replace("", None)
        result[n] = df
    return result

def to_date_col(df, col):
    if col in df.columns: df[col] = df[col].apply(serial_to_date)
    return df

@st.cache_data(ttl=300)
def load_data():
    raw = read_all_sheets_batch(SHEET_NAMES)
    san_pham_df = raw["San_pham"]
    khach_hang_df = raw["Khach_hang"]
    nhan_vien_df = raw["Nhan_vien"]
    lich_su_gia_df = to_date_col(to_date_col(raw["Lich_su_gia"], "Ngay_bat_dau"), "Ngay_ket_thuc")
    don_hang_df = to_date_col(raw["Don_hang"], "Ngay_len_don")
    ctdh_df = raw["Chi_tiet_don_hang"]
    vat_df = raw.get("Hoa_don_VAT", pd.DataFrame())

    if not khach_hang_df.empty:
        if "Ma_KH" not in khach_hang_df.columns:
            khach_hang_df.rename(columns={khach_hang_df.columns[0]: "Ma_KH"}, inplace=True)
        if "Ten_NPP" not in khach_hang_df.columns and len(khach_hang_df.columns) > 1:
            khach_hang_df.rename(columns={khach_hang_df.columns[1]: "Ten_NPP"}, inplace=True)

    if "Trang_thai_TT" not in don_hang_df.columns:
        def map_pay(r):
            st_val = safe_str(r.get("Trang_thai"))
            for p in PAYMENT_STATUSES:
                if p.lower() in st_val.lower(): return p
            return "Chưa thanh toán"
        don_hang_df["Trang_thai_TT"] = don_hang_df.apply(map_pay, axis=1)
    else:
        don_hang_df["Trang_thai_TT"] = don_hang_df["Trang_thai_TT"].fillna("Chưa thanh toán")

    def norm_order(s):
        s = safe_str(s).lower()
        if "lên đơn" in s: return "Lên đơn"
        if "gửi kho" in s: return "Gửi kho"
        if any(k in s for k in ["đang giao", "giao hàng"]): return "Đang giao"
        if any(k in s for k in ["đã giao", "đã nhận"]): return "Đã giao"
        return "Lên đơn"
    
    don_hang_df["Trang_thai_Don"] = don_hang_df["Trang_thai"].apply(norm_order)

    for col in ["SL_dat", "Tang", "Don_gia_ap_dung", "Chiet_khau", "Thanh_tien", "San_luong_xuat_kho"]:
        if col in ctdh_df.columns:
            ctdh_df[col] = pd.to_numeric(ctdh_df[col], errors="coerce").fillna(0)

    return {
        "san_pham": san_pham_df, "khach_hang": khach_hang_df, "nhan_vien": nhan_vien_df,
        "lich_su_gia": lich_su_gia_df, "don_hang": don_hang_df, "ctdh": ctdh_df, "vat": vat_df
    }

def get_ws(name): return get_spreadsheet().worksheet(name)
def refresh(): load_data.clear()

def next_code(ws, col_index, prefix, width):
    col = ws.col_values(col_index)[1:]
    nums = [int(str(v).replace(prefix, "").strip()) for v in col if str(v).replace(prefix, "").strip().isdigit()]
    return f"{prefix}{str((max(nums) + 1) if nums else 1).zfill(width)}"

def lookup_gia(ma_sp, ngay, lich_su_gia_df):
    if lich_su_gia_df is None or lich_su_gia_df.empty or "Ma_SP" not in lich_su_gia_df.columns:
        return 0.0
    df = lich_su_gia_df[lich_su_gia_df["Ma_SP"].astype(str).str.strip().str.upper() == str(ma_sp).strip().upper()]
    if df.empty:
        return 0.0
    valid = df[
        (df["Ngay_bat_dau"].notna())
        & (df["Ngay_bat_dau"] <= ngay)
        & (df["Ngay_ket_thuc"].isna() | (df["Ngay_ket_thuc"] >= ngay))
    ].sort_values("Ngay_bat_dau")
    if valid.empty:
        return 0.0
    raw_val = valid.iloc[-1].get("Gia_ap_dung")
    if raw_val is None or pd.isna(raw_val):
        return 0.0
    if isinstance(raw_val, str):
        s_num = raw_val.strip().replace("đ", "").replace("₫", "").replace(" ", "")
        # Xử lý định dạng dấu chấm nghìn VN (vd: "856.800") hoặc dấu phẩy thập phân
        if "." in s_num and "," not in s_num:
            parts = s_num.split(".")
            if len(parts[-1]) == 3 and all(p.isdigit() for p in parts):
                s_num = "".join(parts)
        elif "," in s_num:
            s_num = s_num.replace(".", "").replace(",", ".")
        raw_val = s_num
    try:
        return float(raw_val)
    except (ValueError, TypeError):
        return 0.0

def find_row_by_code(ws, code, col_index=1):
    for i, v in enumerate(ws.col_values(col_index), start=1):
        if str(v).strip() == str(code).strip(): return i
    return None

def get_kh_dict(ma_kh_val, kh_df):
    if not ma_kh_val or kh_df.empty: return {}
    col_ma = "Ma_KH" if "Ma_KH" in kh_df.columns else kh_df.columns[0]
    matched = kh_df[kh_df[col_ma].astype(str).str.strip().str.lower() == str(ma_kh_val).strip().lower()]
    return matched.iloc[0].to_dict() if not matched.empty else {}

def update_order_both_statuses(ma_don, new_order_status, new_payment_status):
    today = (datetime.utcnow() + timedelta(hours=7)).strftime("%Y-%m-%d")
    don_hang_ws = get_ws("Don_hang")
    row = find_row_by_code(don_hang_ws, ma_don, col_index=1)
    if row:
        headers = don_hang_ws.row_values(1)
        col_pay = (headers.index("Trang_thai_TT") + 1) if "Trang_thai_TT" in headers else 11
        don_hang_ws.batch_update([
            {"range": gspread.utils.rowcol_to_a1(row, 5), "values": [[new_order_status]]},
            {"range": gspread.utils.rowcol_to_a1(row, 8), "values": [[today]]},
            {"range": gspread.utils.rowcol_to_a1(row, col_pay), "values": [[new_payment_status]]}
        ], value_input_option="USER_ENTERED")

    ctdh_ws = get_ws("Chi_tiet_don_hang")
    ma_don_col = ctdh_ws.col_values(2)
    updates = [{"range": gspread.utils.rowcol_to_a1(i, 10), "values": [[new_order_status]]} for i, v in enumerate(ma_don_col, start=1) if str(v).strip() == str(ma_don).strip()]
    if updates: ctdh_ws.batch_update(updates, value_input_option="USER_ENTERED")
    refresh()

def bulk_update_order_statuses(ma_don_list, new_order_status=None, new_payment_status=None):
    """Cập nhật hàng loạt trạng thái giao hàng và/hoặc thanh toán cho nhiều đơn bằng batch_update."""
    targets = {str(m).strip() for m in ma_don_list if str(m).strip()}
    if not targets or (not new_order_status and not new_payment_status):
        return 0
    today = (datetime.utcnow() + timedelta(hours=7)).strftime("%Y-%m-%d")
    don_hang_ws = get_ws("Don_hang")
    headers = don_hang_ws.row_values(1)
    col_pay = (headers.index("Trang_thai_TT") + 1) if "Trang_thai_TT" in headers else 11

    dh_col1 = don_hang_ws.col_values(1)
    dh_updates = []
    updated_count = 0
    for r_idx, v in enumerate(dh_col1, start=1):
        if r_idx == 1:
            continue
        if str(v).strip() in targets:
            updated_count += 1
            if new_order_status:
                dh_updates.append({"range": gspread.utils.rowcol_to_a1(r_idx, 5), "values": [[new_order_status]]})
            dh_updates.append({"range": gspread.utils.rowcol_to_a1(r_idx, 8), "values": [[today]]})
            if new_payment_status:
                dh_updates.append({"range": gspread.utils.rowcol_to_a1(r_idx, col_pay), "values": [[new_payment_status]]})

    if dh_updates:
        don_hang_ws.batch_update(dh_updates, value_input_option="USER_ENTERED")

    if new_order_status:
        ctdh_ws = get_ws("Chi_tiet_don_hang")
        ma_don_col = ctdh_ws.col_values(2)
        ct_updates = [
            {"range": gspread.utils.rowcol_to_a1(i, 10), "values": [[new_order_status]]}
            for i, v in enumerate(ma_don_col, start=1)
            if i > 1 and str(v).strip() in targets
        ]
        if ct_updates:
            ctdh_ws.batch_update(ct_updates, value_input_option="USER_ENTERED")

    refresh()
    return updated_count

def delete_order_completely(ma_don):
    try:
        ws = get_ws("Chi_tiet_don_hang")
        vals = ws.col_values(2)
        for i in range(len(vals), 0, -1):
            if str(vals[i-1]).strip() == str(ma_don).strip(): ws.delete_rows(i)
    except Exception: pass
    try:
        ws = get_ws("Don_hang")
        row = find_row_by_code(ws, ma_don, 1)
        if row: ws.delete_rows(row)
    except Exception: pass
    delete_vat_record(ma_don)
    refresh()

def get_upload_endpoint():
    try:
        u = st.secrets.get("DRIVE_UPLOAD_URL", "").strip()
        if u.startswith("http"): return u
    except Exception: pass
    return DEFAULT_SCRIPT_URL

def get_vat_sheet():
    sh = get_spreadsheet()
    try: return sh.worksheet("Hoa_don_VAT")
    except Exception:
        ws = sh.add_worksheet(title="Hoa_don_VAT", rows=100, cols=6)
        ws.append_row(["Ma_HD_VAT", "Ma_don", "Ma_KH", "Ten_file", "Ngay_tai_len", "Link_Drive"])
        return ws

def get_vat_link_from_df(ma_don, vat_df):
    if vat_df is None or vat_df.empty or "Ma_don" not in vat_df.columns:
        return None
    target = str(ma_don).strip()
    matched = vat_df[vat_df["Ma_don"].astype(str).str.strip() == target]
    if matched.empty:
        return None
    for _, r in matched.iterrows():
        l = safe_str(r.get("Link_Drive")) or safe_str(r.get("Link_file_PDF"))
        if l.startswith("http"):
            return l
    return None

def get_vat_link_from_sheet(ma_don):
    try:
        for r in get_vat_sheet().get_all_records():
            if str(r.get("Ma_don")).strip() == str(ma_don).strip():
                l = r.get("Link_Drive") or r.get("Link_file_PDF") or ""
                if str(l).startswith("http"): return l
    except Exception: pass
    return None

def upload_vat_directly_to_drive(ma_don, ma_kh, uploaded_file):
    url = get_upload_endpoint()
    _, ext = os.path.splitext(uploaded_file.name)
    payload = {
        "folderId": VAT_FOLDER_ID,
        "fileName": f"{ma_don}_VAT{ext.lower()}",
        "mimeType": uploaded_file.type or "application/pdf",
        "base64Data": base64.b64encode(uploaded_file.getvalue()).decode()
    }
    r_http = requests.post(url, data=json.dumps(payload), headers={"Content-Type": "application/json"}, timeout=60)
    r_http.raise_for_status()
    resp = r_http.json()
    if resp.get("status") == "success":
        file_url = resp.get("fileUrl")
        ws = get_vat_sheet()
        row = find_row_by_code(ws, ma_don, 2)
        today_str = (datetime.utcnow() + timedelta(hours=7)).strftime("%Y-%m-%d %H:%M")
        if row:
            ws.batch_update([
                {"range": f"{gspread.utils.rowcol_to_a1(row, 4)}:{gspread.utils.rowcol_to_a1(row, 6)}", "values": [[uploaded_file.name, today_str, file_url]]}
            ], value_input_option="USER_ENTERED")
        else:
            ws.append_row([next_code(ws, 1, "HDVAT", 4), ma_don, ma_kh, uploaded_file.name, today_str, file_url], value_input_option="USER_ENTERED")
        refresh()
        return file_url
    raise Exception(resp.get("message", "Lỗi tải file"))

def delete_vat_record(ma_don):
    try:
        ws = get_vat_sheet()
        row = find_row_by_code(ws, ma_don, 2)
        if row:
            ws.delete_rows(row)
            refresh()
    except Exception: pass

@st.cache_resource
def get_font(size):
    candidates = [os.path.join(os.path.dirname(__file__), "fonts", "NotoSans.ttf"), "NotoSans.ttf"]
    for p in candidates:
        if os.path.exists(p): return ImageFont.truetype(p, size)
    raise FileNotFoundError("NotoSans font missing.")

def draw_bold(draw, pos, text, font, fill):
    x, y = pos
    draw.text((x, y), text, font=font, fill=fill)
    draw.text((x + 0.6, y), text, font=font, fill=fill)

def draw_wrapped_text(d, pos, text, font, fill, max_width, line_spacing=6):
    x, y = pos
    lines, curr = [], ""
    for w in text.split(" "):
        test = (curr + " " + w).strip()
        if (d.textbbox((0, 0), test, font=font)[2] - d.textbbox((0, 0), test, font=font)[0]) <= max_width:
            curr = test
        else:
            if curr: lines.append(curr)
            curr = w
    if curr: lines.append(curr)
    for l in lines:
        d.text((x, y), l, font=font, fill=fill)
        y += (d.textbbox((0, 0), l, font=font)[3] - d.textbbox((0, 0), l, font=font)[1]) + line_spacing
    return y

def _render_order_slip_bytes(ma_don, order_row, items_df, kh_dict, include_images=True):
    W = 930 if include_images else 860
    row_h = 54 if include_images else 34
    thumb_sz = 44
    f_title, f_h, f_n = get_font(26), get_font(16), get_font(14)
    # Tăng chiều cao dự phòng để sản phẩm nhiều dòng / có ảnh không bị tràn khung
    H = 650 + (75 if include_images else 60) * (len(items_df) + 2) + 300
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, W, 80], fill=GREEN)
    draw_bold(d, (24, 16), "VIFEX", f_title, "white")
    d.text((24, 50), "PHIẾU XUẤT ĐƠN HÀNG (không phải hóa đơn VAT)", font=get_font(14), fill="white")

    y = 100
    max_info_w = W - 48
    ten_cty = safe_str(kh_dict.get("Ten_cong_ty_GPKD")) or safe_str(kh_dict.get("Ten_NPP"))
    ten_npp = safe_str(kh_dict.get("Ten_NPP"))
    dia_chi = safe_str(kh_dict.get("Dia_chi_giao_phu")) or safe_str(kh_dict.get("Dia_chi_GPKD"))
    sdt = safe_str(kh_dict.get("SDT_phu"))
    mst = safe_str(kh_dict.get("MST"))

    draw_bold(d, (24, y), f"Mã đơn: {ma_don}", f_h, "black")
    if mst:
        tw = d.textbbox((0, 0), f"MST: {mst}", font=f_n)[2] - d.textbbox((0, 0), f"MST: {mst}", font=f_n)[0]
        draw_bold(d, (W - 24 - tw, y + 1), f"MST: {mst}", f_n, "black")
    y += 26
    d.text((24, y), f"Ngày lên đơn: {order_row.get('Ngay_len_don')}", font=f_n, fill="black"); y += 24
    if ten_cty: y = draw_wrapped_text(d, (24, y), f"Khách hàng: {ten_cty}", f_n, "black", max_info_w)
    if ten_npp: y = draw_wrapped_text(d, (24, y), f"NHÀ PHÂN PHỐI : {ten_npp}", f_n, "black", max_info_w)
    if dia_chi: y = draw_wrapped_text(d, (24, y), f"Địa chỉ giao: {dia_chi}", f_n, "black", max_info_w)
    if sdt: d.text((24, y), f"SĐT người nhận: {sdt}", font=f_n, fill="black"); y += 24
    y += 8; d.line([24, y, W - 24, y], fill="#ddd", width=1); y += 10

    if include_images:
        draw_bold(d, (24, y), "Ảnh", f_n, GREEN)
        cols_x = [80, 340, 435, 500, 570, 690, 800]
        sp_max_w = 250
    else:
        cols_x = [24, 275, 370, 440, 520, 640, 750]
        sp_max_w = 245

    for x, h in zip(cols_x, ["Sản phẩm", "Đơn giá", "SL đặt", "Tặng", "Tổng tiền", "Chiết khấu", "Thành tiền"]):
        draw_bold(d, (x, y), h, f_n, GREEN)
    y += 32; d.line([24, y - 6, W - 24, y - 6], fill="#ddd", width=1)

    total = 0
    for idx_r, (_, r) in enumerate(items_df.iterrows()):
        thanh_tien = float(r["Thanh_tien"])
        total += thanh_tien

        if include_images:
            ma_sp_r = safe_str(r.get("Ma_SP"))
            thumb_im = get_local_product_pil_image(ma_sp_r, size=(thumb_sz, thumb_sz), radius=6)
            if thumb_im is not None:
                img.paste(thumb_im, (24, y), thumb_im)
                d.rounded_rectangle([24, y, 24 + thumb_sz - 1, y + thumb_sz - 1], radius=6, outline="#E5E7EB", width=1)
            else:
                d.rounded_rectangle([24, y, 24 + thumb_sz - 1, y + thumb_sz - 1], radius=6, fill="#F9FAFB", outline="#E5E7EB", width=1)

        # Tự động xuống dòng hiển thị trọn vẹn 100% tên sản phẩm, không bao giờ bị cắt
        sp_name = safe_str(r.get("Ten_SP"))
        text_y = y + 4 if include_images else y
        sp_end_y = draw_wrapped_text(d, (cols_x[0], text_y), sp_name, f_n, "black", max_width=sp_max_w, line_spacing=4)
        row_actual_h = max(row_h, (sp_end_y - y) + 10)

        d.text((cols_x[1], text_y), money(r["Don_gia_ap_dung"]), font=f_n, fill="black")
        d.text((cols_x[2], text_y), str(int(r["SL_dat"])), font=f_n, fill="black")
        d.text((cols_x[3], text_y), str(int(r["Tang"])), font=f_n, fill="black")
        d.text((cols_x[4], text_y), money(float(r["SL_dat"]) * float(r["Don_gia_ap_dung"])), font=f_n, fill="black")
        d.text((cols_x[5], text_y), money(r["Chiet_khau"]), font=f_n, fill="black")
        d.text((cols_x[6], text_y), money(thanh_tien), font=f_n, fill="black")
        y += row_actual_h
        if include_images and idx_r < len(items_df) - 1:
            d.line([24, y - 5, W - 24, y - 5], fill="#F1F5F9", width=1)

    d.line([24, y, W - 24, y], fill="#ddd", width=1); y += 14
    draw_bold(d, (cols_x[5], y), "TỔNG CỘNG:", f_h, RED)
    draw_bold(d, (cols_x[6], y), money(total), f_h, RED)
    y += 32
    d.text((24, y), f"Hình thức thanh toán: {order_row.get('Hinh_thuc_thanh_toan', '')}", font=f_n, fill="black"); y += 22
    if safe_str(order_row.get("Ghi_chu_thanh_toan")):
        y = draw_wrapped_text(d, (24, y), f"Ghi chú: {order_row['Ghi_chu_thanh_toan']}", f_n, "black", max_info_w)

    y += 10; d.line([24, y, W - 24, y], fill="#eee", width=1); y += 14
    qr = get_qr_bank_image()
    if qr:
        img.paste(qr.resize((120, 120)), (24, y))
        draw_bold(d, (162, y + 10), "THÔNG TIN THANH TOÁN CHUYỂN KHOẢN:", f_h, GREEN)
        draw_bold(d, (162, y + 36), "STK Vietinbank: 116003017106", f_n, "black")
        d.text((162, y + 58), "Chủ TK: Công ty TNHH VIFEX", font=f_n, fill="black")
        y += 135
    else:
        draw_bold(d, (24, y), "STK Vietinbank: 116003017106 - Công ty TNHH VIFEX", f_n, GREEN); y += 28

    buf = io.BytesIO()
    img.crop((0, 0, W, max(y + 20, 320))).save(buf, format="PNG")
    return buf.getvalue()

@st.cache_data(ttl=300, show_spinner=False)
def _cached_order_slip_bytes(cache_key, ma_don, order_row, items_df, kh_dict, include_images):
    return _render_order_slip_bytes(ma_don, order_row, items_df, kh_dict, include_images=include_images)

def generate_order_slip(ma_don, order_row, items_df, kh_dict, include_images=True):
    items_sig = tuple(
        (
            safe_str(r.get("Ma_SP")),
            safe_str(r.get("Ten_SP")),
            float(r.get("SL_dat", 0) or 0),
            float(r.get("Tang", 0) or 0),
            float(r.get("Don_gia_ap_dung", 0) or 0),
            float(r.get("Chiet_khau", 0) or 0),
            float(r.get("Thanh_tien", 0) or 0),
        )
        for _, r in items_df.iterrows()
    )
    order_sig = (
        safe_str(order_row.get("Ngay_len_don")),
        safe_str(order_row.get("Hinh_thuc_thanh_toan")),
        safe_str(order_row.get("Ghi_chu_thanh_toan")),
    )
    kh_sig = (
        safe_str(kh_dict.get("Ten_cong_ty_GPKD")),
        safe_str(kh_dict.get("Ten_NPP")),
        safe_str(kh_dict.get("Dia_chi_giao_phu")),
        safe_str(kh_dict.get("Dia_chi_GPKD")),
        safe_str(kh_dict.get("SDT_phu")),
        safe_str(kh_dict.get("MST")),
    )
    cache_key = (str(ma_don), bool(include_images), order_sig, items_sig, kh_sig)
    return _cached_order_slip_bytes(cache_key, ma_don, order_row, items_df, kh_dict, include_images)

data = load_data()
san_pham_df = data["san_pham"]
khach_hang_df = data["khach_hang"]
nhan_vien_df = data["nhan_vien"]
lich_su_gia_df = data["lich_su_gia"]
don_hang_df = data["don_hang"]
ctdh_df = data["ctdh"]
vat_df = data.get("vat", pd.DataFrame())

if khach_hang_df.empty or san_pham_df.empty:
    st.warning("Chưa có dữ liệu Khách hàng hoặc Sản phẩm."); st.stop()

@st.cache_data(ttl=300, show_spinner=False)
def build_order_lookup_maps(_ctdh_df, _don_hang_df, _san_pham_df, _khach_hang_df):
    qty_map = {}
    total_map = {}
    cat_map = {}
    kh_map = {}

    if _khach_hang_df is not None and not _khach_hang_df.empty:
        col_ma_kh = "Ma_KH" if "Ma_KH" in _khach_hang_df.columns else _khach_hang_df.columns[0]
        for _, r in _khach_hang_df.iterrows():
            k = safe_str(r.get(col_ma_kh)).lower()
            if k and k not in kh_map:
                kh_map[k] = r.to_dict()

    col_dm = next((c for c in _san_pham_df.columns if "nhom" in str(c).lower() or "danh_muc" in str(c).lower()), "Nhom_danh_muc")
    sp_cat_map = {}
    if col_dm in _san_pham_df.columns and "Ma_SP" in _san_pham_df.columns:
        for _, r in _san_pham_df[["Ma_SP", col_dm]].drop_duplicates(subset=["Ma_SP"]).iterrows():
            sp_k = safe_str(r.get("Ma_SP"))
            dm_v = safe_str(r.get(col_dm))
            if sp_k and dm_v:
                sp_cat_map[sp_k] = dm_v

    _merged = pd.DataFrame()
    if _ctdh_df is not None and not _ctdh_df.empty and _don_hang_df is not None and not _don_hang_df.empty:
        dh_cols = [c for c in ["Ma_don", "Ngay_len_don", "Ma_KH", "Sale_phu_trach", "Trang_thai", "Trang_thai_Don", "Trang_thai_TT"] if c in _don_hang_df.columns]
        _merged = _ctdh_df.merge(_don_hang_df[dh_cols], on="Ma_don", how="left")

        if "Ma_don" in _ctdh_df.columns:
            sl_series = pd.to_numeric(_ctdh_df.get("SL_dat", 0), errors="coerce").fillna(0)
            tg_series = pd.to_numeric(_ctdh_df.get("Tang", 0), errors="coerce").fillna(0)
            tt_series = pd.to_numeric(_ctdh_df.get("Thanh_tien", 0), errors="coerce").fillna(0)
            tmp_ct = pd.DataFrame({
                "Ma_don": _ctdh_df["Ma_don"].astype(str).str.strip(),
                "tot_qty": sl_series + tg_series,
                "tot_money": tt_series,
                "cat": _ctdh_df.get("Ma_SP", pd.Series(dtype=str)).astype(str).str.strip().map(sp_cat_map).fillna("")
            })
            grp_num = tmp_ct.groupby("Ma_don", as_index=True).agg(tot_qty=("tot_qty", "sum"), tot_money=("tot_money", "sum"))
            for md, row_g in grp_num.iterrows():
                qty_map[md] = int(row_g["tot_qty"])
                total_map[md] = float(row_g["tot_money"])

            for md, g_sub in tmp_ct[tmp_ct["cat"] != ""].groupby("Ma_don"):
                cats_u = []
                for c_item in g_sub["cat"].tolist():
                    if c_item and c_item not in cats_u:
                        cats_u.append(c_item)
                cat_map[md] = ", ".join(cats_u)

    return _merged, qty_map, total_map, cat_map, kh_map

merged, _ORDER_QTY_MAP, _ORDER_TOTAL_MAP, _ORDER_CAT_MAP, _KH_LOOKUP_MAP = build_order_lookup_maps(
    ctdh_df, don_hang_df, san_pham_df, khach_hang_df
)

def get_kh_dict_fast(ma_kh_val):
    k = safe_str(ma_kh_val).lower()
    if k in _KH_LOOKUP_MAP:
        return _KH_LOOKUP_MAP[k]
    return get_kh_dict(ma_kh_val, khach_hang_df)

def order_total_quantity(ma_don):
    return _ORDER_QTY_MAP.get(str(ma_don).strip(), 0)

def order_categories(ma_don):
    return _ORDER_CAT_MAP.get(str(ma_don).strip(), "")

def order_total(ma_don):
    return _ORDER_TOTAL_MAP.get(str(ma_don).strip(), 0.0)

if "selected_order" not in st.session_state: st.session_state.selected_order = None
if "nav" not in st.session_state: st.session_state.nav = "Trang chủ"
if "order_items_count" not in st.session_state: st.session_state.order_items_count = 1
if "order_form_version" not in st.session_state: st.session_state.order_form_version = 0
if "home_filter_category" not in st.session_state: st.session_state.home_filter_category = None
if "home_filter_value" not in st.session_state: st.session_state.home_filter_value = None

NAV_OPTIONS = ["Trang chủ", "Đơn hàng", "Lên đơn", "Báo giá", "Lương Sale", "Dashboard", "Khách hàng"]
NAV_SVG_ICONS = {
    "Trang chủ": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 10.5L12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1v-9.5z"/></svg>',
    "Đơn hàng": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V2h6v2"/><path d="M9 9h6"/><path d="M9 13h6"/><path d="M9 17h4"/></svg>',
    "Lên đơn": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M12 8v8"/><path d="M8 12h8"/></svg>',
    "Báo giá": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20.59 13.41l-7.17 7.17a2 2 0 0 1-2.83 0L2 12V2h10l8.59 8.59a2 2 0 0 1 0 2.82z"/><circle cx="7" cy="7" r="1.5"/></svg>',
    "Lương Sale": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M14.5 9.5c-.5-.8-1.4-1.2-2.5-1.2-1.4 0-2.5.7-2.5 1.7 0 2.3 5 1.2 5 3.8 0 1.1-1.1 1.9-2.6 1.9-1.2 0-2.1-.5-2.6-1.4"/><path d="M12 6.5v11"/></svg>',
    "Dashboard": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><rect x="7" y="12" width="3" height="6"/><rect x="12" y="8" width="3" height="10"/><rect x="17" y="5" width="3" height="13"/></svg>',
    "Khách hàng": '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/></svg>',
}

with st.sidebar:
    _logo_b64 = get_logo_base64()
    _logo_el = f'<img src="data:image/png;base64,{_logo_b64}" />' if _logo_b64 else '<span style="font-weight:800;color:#15503F;">V</span>'
    st.markdown(
        f'<div class="sb-brand">'
        f'<div class="sb-brand-logo">{_logo_el}</div>'
        f'<div><div class="sb-brand-title">VIFEX OMS</div><div class="sb-brand-sub">Quản lý đơn hàng</div></div>'
        f'</div>',
        unsafe_allow_html=True
    )
    st.markdown("""
    <style>
    section[data-testid="stSidebar"] div[class*="st-key-sb_item_"] div[data-testid="stHorizontalBlock"] {
        align-items: center !important;
        gap: 0px !important;
    }
    section[data-testid="stSidebar"] div[class*="st-key-sb_item_"] button {
        border-radius: 10px !important;
        padding: 7px 10px !important;
        justify-content: flex-start !important;
        font-size: 13.5px !important;
    }
    </style>
    """, unsafe_allow_html=True)
    for opt in NAV_OPTIONS:
        legacy_nav_val = f"NAV_PLACEHOLDER {opt}"
        is_active = (st.session_state.nav in [opt, f"🏠 {opt}", f"📦 {opt}", f"➕ {opt}", f"📄 {opt}", f"💰 {opt}", f"📊 {opt}", f"👥 {opt}"])
        with st.container(key=f"sb_item_{opt}"):
            ic_col, btn_col = st.columns([0.16, 0.84], vertical_alignment="center")
            ic_col.markdown(
                f'<div style="display:flex;align-items:center;justify-content:center;color:{"#15503F" if is_active else "#334155"};padding-left:4px;">{NAV_SVG_ICONS[opt]}</div>',
                unsafe_allow_html=True
            )
            if btn_col.button(opt, key=f"nav_{opt}", type="primary" if is_active else "secondary", use_container_width=True):
                st.session_state.nav = opt
                st.rerun()
    st.markdown("---")
    if st.button("🔄  Làm mới dữ liệu", key="sb_refresh_btn", type="secondary", use_container_width=True):
        refresh()
        st.rerun()
    st.markdown(
        '<div class="sb-user-card">'
        '<div class="sb-avatar">C</div>'
        '<div><div class="sb-user-name">Coco</div><div class="sb-user-role">Quản trị vận hành</div></div>'
        '</div>',
        unsafe_allow_html=True
    )

nav = st.session_state.nav

def render_order_detail_inline(ma_don):
    order_rows = don_hang_df[don_hang_df["Ma_don"] == ma_don]
    if order_rows.empty: return
    order_row = order_rows.iloc[0]
    kh_dict = get_kh_dict_fast(safe_str(order_row.get("Ma_KH")))
    items = ctdh_df[ctdh_df["Ma_don"] == ma_don].merge(san_pham_df[["Ma_SP", "Ten_SP", "Nhom_danh_muc"]], on="Ma_SP", how="left")

    ten_cty = safe_str(kh_dict.get("Ten_cong_ty_GPKD")) or safe_str(kh_dict.get("Ten_NPP"))
    ten_npp = safe_str(kh_dict.get("Ten_NPP")) or safe_str(order_row.get("Ma_KH"))
    dia_chi = safe_str(kh_dict.get("Dia_chi_giao_phu")) or safe_str(kh_dict.get("Dia_chi_GPKD"))
    sdt = safe_str(kh_dict.get("SDT_phu"))
    ten_nhan = safe_str(kh_dict.get("Ten_nguoi_nhan_phu"))

    with st.container(border=True):
        st.markdown(f"#### Chi tiết đơn: `{ma_don}`")
        cb1, cb2 = st.columns(2)
        cb1.markdown(f"**Giao hàng:** {order_status_badge_html(order_row.get('Trang_thai_Don'))}", unsafe_allow_html=True)
        cb2.markdown(f"**Thanh toán:** {payment_status_badge_html(order_row.get('Trang_thai_TT'))}", unsafe_allow_html=True)
        st.write(f"**Khách hàng:** {ten_cty}")
        st.write(f"**NHÀ PHÂN PHỐI :** {ten_npp}")
        st.write(f"**Ngày lên đơn:** {order_row.get('Ngay_len_don')}")
        st.write(f"**Hình thức thanh toán:** {order_row.get('Hinh_thuc_thanh_toan', '')}")
        if safe_str(order_row.get("Ghi_chu_thanh_toan")): st.write(f"**Ghi chú:** {order_row['Ghi_chu_thanh_toan']}")

        nhom_str = ", ".join(items["Nhom_danh_muc"].dropna().unique().tolist()) or "Hàng hóa"
        nguoi_nhan_str = " - ".join([p for p in [ten_nhan, sdt, dia_chi] if p]) or "Chưa có thông tin nhận"
        with st.expander("📋 **Xem nhanh thông tin gửi hàng (dạng chữ):**", expanded=True):
            st.markdown(f"""
            <div class="quick-order-card">
                <div><span class="label">Đặt hàng:</span> {nhom_str}</div>
                <div><span class="label">NPP:</span> {ten_npp}</div>
                <div><span class="label">Ngày lên đơn:</span> {order_row.get('Ngay_len_don')}</div>
                <div><span class="label">Người nhận:</span> {nguoi_nhan_str}</div>
                <div><span class="label">Số lượng:</span> {int(items.get('SL_dat', 0).sum() + items.get('Tang', 0).sum())}</div>
                <div><span class="label">Ghi chú:</span> {safe_str(order_row.get('Ghi_chu_thanh_toan')) or 'Không có'}</div>
            </div>""", unsafe_allow_html=True)

        show_df = pd.DataFrame({
            "Sản phẩm": items["Ten_SP"], "Đơn giá": items["Don_gia_ap_dung"].apply(money),
            "SL đặt": items["SL_dat"].astype(int), "Tặng": items["Tang"].astype(int),
            "Tổng tiền": (items["SL_dat"] * items["Don_gia_ap_dung"]).apply(money),
            "Chiết khấu": items["Chiet_khau"].apply(money), "Thành tiền": items["Thanh_tien"].apply(money)
        })
        st.dataframe(show_df, hide_index=True, use_container_width=True)
        st.markdown(f"<div style='font-size:16px;font-weight:700;color:{GREEN};text-align:right;'>Tổng cộng: {money(items['Thanh_tien'].sum())}</div>", unsafe_allow_html=True)

        st.markdown("<div style='font-size:13px;font-weight:700;color:#15503F;margin:8px 0 4px 0;'>CẬP NHẬT TIẾN ĐỘ ĐƠN HÀNG & THANH TOÁN</div>", unsafe_allow_html=True)
        cst1, cst2, cst3 = st.columns([1.5, 1.5, 1])
        with cst1: new_order_st = st.selectbox("📦 Tiến độ giao hàng", ORDER_STATUSES, index=ORDER_STATUSES.index(order_row.get("Trang_thai_Don", "Lên đơn")), key=f"sel_o_{ma_don}")
        with cst2: new_pay_st = st.selectbox("💳 Thanh toán & VAT", PAYMENT_STATUSES, index=PAYMENT_STATUSES.index(order_row.get("Trang_thai_TT", "Chưa thanh toán")), key=f"sel_p_{ma_don}")
        with cst3:
            st.write(""); st.write("")
            if st.button("💾 Lưu thay đổi", key=f"save_{ma_don}", type="primary", use_container_width=True):
                update_order_both_statuses(ma_don, new_order_st, new_pay_st); st.success("Đã cập nhật!"); st.rerun()

        ca1, ca2 = st.columns(2)
        with ca1:
            preview_key = f"show_preview_{ma_don}"
            if preview_key not in st.session_state: st.session_state[preview_key] = False
            if st.button("🙈 Đóng phiếu xuất" if st.session_state[preview_key] else "🖼️ Xem Phiếu xuất đơn", key=f"btn_p_{ma_don}", use_container_width=True):
                st.session_state[preview_key] = not st.session_state[preview_key]; st.rerun()
        with ca2:
            vat_url = get_vat_link_from_df(ma_don, vat_df)
            if vat_url: st.link_button("📄 Mở File Hóa đơn VAT (Drive)", url=vat_url, use_container_width=True)
            else: st.button("☁️ Chưa có File VAT", disabled=True, use_container_width=True)

        if st.session_state.get(f"show_preview_{ma_don}", False):
            inc_img = st.toggle("🖼️ Kèm ảnh SP trên phiếu xuất", value=True, key=f"slip_img_{ma_don}")
            png = generate_order_slip(ma_don, order_row, items, kh_dict, include_images=inc_img)
            st.image(png, use_container_width=True)
            st.download_button("📥 Tải ảnh phiếu xuất (PNG)", data=png, file_name=f"{ma_don}_phieu_xuat.png", mime="image/png", key=f"dl_{ma_don}", use_container_width=True)

        ce1, ce2 = st.columns(2)
        with ce1:
            with st.expander("☁️ **Quản lý Hóa đơn VAT**"):
                vat_ver_key = f"vat_up_ver_{ma_don}"
                if vat_ver_key not in st.session_state:
                    st.session_state[vat_ver_key] = 0
                vat_msg_key = f"vat_msg_{ma_don}"
                if vat_msg_key in st.session_state:
                    st.success(st.session_state[vat_msg_key])
                    del st.session_state[vat_msg_key]

                vat_url = get_vat_link_from_df(ma_don, vat_df)
                if vat_url:
                    st.info("✅ Đã có file trên Google Drive."); st.markdown(f"👉 [Mở xem file]({vat_url})")
                    if st.button("🗑️ Xóa hóa đơn này", key=f"del_vat_{ma_don}"):
                        with st.spinner("Đang xóa bản ghi hóa đơn VAT..."):
                            delete_vat_record(ma_don)
                        st.session_state[vat_msg_key] = "Đã xóa hóa đơn VAT!"
                        st.rerun()
                up = st.file_uploader(
                    f"Chọn file cho đơn {ma_don}",
                    type=["pdf", "png", "jpg"],
                    key=f"up_vat_{ma_don}_{st.session_state[vat_ver_key]}"
                )
                if up and st.button("⬆️ Tải lên Google Drive", key=f"save_vat_{ma_don}", type="primary"):
                    try:
                        with st.spinner("Đang tải hóa đơn lên Google Drive & cập nhật hệ thống..."):
                            upload_vat_directly_to_drive(ma_don, safe_str(order_row.get("Ma_KH")), up)
                        st.session_state[vat_ver_key] += 1
                        st.session_state[vat_msg_key] = "✅ Đã tải hóa đơn VAT lên Google Drive thành công!"
                        st.rerun()
                    except Exception as e:
                        st.error(f"Không thể tải file lên: {e}")
        with ce2:
            with st.expander("⚠️ **Xóa đơn hàng này**"):
                if st.checkbox(f"Xác nhận xóa {ma_don}", key=f"chk_del_{ma_don}") and st.button("🗑 Xóa vĩnh viễn", key=f"cfm_del_{ma_don}", type="primary"):
                    delete_order_completely(ma_don); st.session_state.selected_order = None; st.success(f"Đã xóa đơn {ma_don}!"); st.rerun()

        if st.button("← Đóng xem chi tiết", key=f"close_{ma_don}", use_container_width=True):
            st.session_state.selected_order = None; st.rerun()


def build_quotation_html(
    comp_name, comp_addr, comp_hotline, effective_date_str, until_changed,
    customer_label, area_label, items_data, orientation="A4 Dọc (Portrait)",
    flow_text="", term1_text="", term2_text="", bank_line1="", bank_line2="", bank_line3="",
    wishes_text="", show_signatures=False
):
    import html as html_lib
    logo_b64 = get_logo_base64()
    if logo_b64:
        logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="height:64px;object-fit:contain;" />'
    else:
        logo_html = '<div style="font-weight:900;font-size:24px;color:#15503F;">VIFEX</div>'
    chg_txt = ' đến khi có thay đổi' if until_changed else ''
    eff_sub = f'(bảng giá có hiệu lực từ ngày {html_lib.escape(str(effective_date_str))}{chg_txt})'
    has_ck = any(safe_str(it.get('chiet_khau')) not in ['', '0', '0%', '0đ'] for it in items_data)
    has_ctkm = any(safe_str(it.get('ctkm')) not in ['', '-'] for it in items_data)
    headers = ['STT', 'SẢN PHẨM', 'HÌNH ẢNH', 'ĐƠN VỊ/<br/>THÙNG', 'GIÁ NPP<br/>KHU VỰC']
    if has_ck:
        headers.append('CHIẾT<br/>KHẤU')
    if has_ctkm:
        headers.append('CTKM')
    th_html = ''.join(
        f'<th style="background:#EBF5F0;color:#0F172A;font-weight:800;font-size:11.5px;padding:8px 6px;border:1px solid #CBD5E1;text-align:center;">{h}</th>'
        for h in headers
    )
    rows_html = []
    for idx_q, it in enumerate(items_data, start=1):
        img_uri = get_local_product_image_data_uri(it.get('ma_sp', ''))
        if not img_uri and it.get('img_url'):
            img_uri = it['img_url']
        if img_uri:
            img_cell = f'<img src="{img_uri}" style="width:66px;height:66px;object-fit:contain;border-radius:6px;" />'
        else:
            img_cell = '<span style="color:#94A3B8;font-size:11px;">—</span>'
        unit_disp = html_lib.escape(safe_str(it.get('quy_cach')) or safe_str(it.get('dvt')) or 'Thùng')
        price_disp = f"{float(it.get('gia_npp', 0) or 0):,.0f}".replace(',', '.')
        sp_esc = html_lib.escape(safe_str(it.get('ten_sp')))
        cells = [
            f'<td style="border:1px solid #CBD5E1;padding:6px;text-align:center;font-size:12px;">{idx_q}</td>',
            f'<td style="border:1px solid #CBD5E1;padding:6px 8px;text-align:left;font-size:12px;font-weight:600;color:#0F172A;">{sp_esc}</td>',
            f'<td style="border:1px solid #CBD5E1;padding:5px;text-align:center;">{img_cell}</td>',
            f'<td style="border:1px solid #CBD5E1;padding:6px;text-align:center;font-size:12px;">{unit_disp}</td>',
            f'<td style="border:1px solid #CBD5E1;padding:6px 8px;text-align:right;font-size:12.5px;font-weight:700;color:#0F172A;">{price_disp}</td>',
        ]
        if has_ck:
            ck_txt = html_lib.escape(safe_str(it.get('chiet_khau')) or '—')
            cells.append(f'<td style="border:1px solid #CBD5E1;padding:6px;text-align:center;font-size:11.5px;color:#D92B2B;font-weight:600;">{ck_txt}</td>')
        if has_ctkm:
            ctkm_txt = html_lib.escape(safe_str(it.get('ctkm')) or '—')
            cells.append(f'<td style="border:1px solid #CBD5E1;padding:6px;text-align:center;font-size:11.5px;color:#15503F;font-weight:600;">{ctkm_txt}</td>')
        rows_html.append('<tr>' + ''.join(cells) + '</tr>')
    cust_meta = ''
    if customer_label or area_label:
        parts_m = []
        if customer_label:
            parts_m.append(f'Kính gửi: <b>{html_lib.escape(str(customer_label))}</b>')
        if area_label:
            parts_m.append(f'Khu vực: <b>{html_lib.escape(str(area_label))}</b>')
        cust_meta = '<div style="font-size:12px;color:#334155;margin:4px 0 8px 0;text-align:left;">' + ' &nbsp;|&nbsp; '.join(parts_m) + '</div>'
    sig_html = ''
    if show_signatures:
        sig_html = (
            '<div style="display:flex;justify-content:space-between;margin-top:18px;padding:0 28px;font-size:12px;text-align:center;">'
            '<div><b>ĐẠI DIỆN CÔNG TY TNHH VIFEX</b><br/><span style="font-size:11px;color:#64748B;">(Ký và đóng dấu)</span></div>'
            '<div><b>ĐẠI DIỆN NHÀ PHÂN PHỐI</b><br/><span style="font-size:11px;color:#64748B;">(Ký và ghi rõ họ tên)</span></div>'
            '</div>'
        )
    max_w = '920px' if 'Ngang' in orientation else '740px'
    body_rows = ''.join(rows_html)
    out_html = (
        f'<div style="background:#FFFFFF;border:1px solid #E2E8F0;border-radius:10px;padding:18px 20px;max-width:{max_w};margin:0 auto;font-family:\'Times New Roman\', serif;color:#0F172A;">'
        f'<div style="display:flex;align-items:center;justify-content:space-between;gap:12px;margin-bottom:6px;">'
        f'<div style="flex:0 0 110px;text-align:left;">{logo_html}</div>'
        f'<div style="flex:1;text-align:center;line-height:1.4;">'
        f'<div style="font-size:15px;font-weight:800;">{html_lib.escape(str(comp_name))}</div>'
        f'<div style="font-size:12px;font-weight:700;">{html_lib.escape(str(comp_addr))}</div>'
        f'<div style="font-size:12px;font-weight:700;">{html_lib.escape(str(comp_hotline))}</div>'
        f'</div>'
        f'<div style="flex:0 0 40px;"></div>'
        f'</div>'
        f'<div style="text-align:center;margin:8px 0 6px 0;">'
        f'<div style="font-size:20px;font-weight:800;letter-spacing:0.5px;">BẢNG GIÁ</div>'
        f'<div style="font-size:12px;font-style:italic;font-weight:700;">{eff_sub}</div>'
        f'</div>'
        f'{cust_meta}'
        f'<table style="width:100%;border-collapse:collapse;margin-top:4px;">'
        f'<thead><tr>{th_html}</tr></thead>'
        f'<tbody>{body_rows}</tbody>'
        f'</table>'
        f'<div style="margin-top:14px;font-size:12px;line-height:1.6;">'
        f'<div style="display:flex;align-items:baseline;gap:8px;color:#D92B2B;font-weight:800;margin-bottom:6px;">'
        f'<span style="white-space:nowrap;">Quy trình:</span>'
        f'<span>{html_lib.escape(str(flow_text))}</span>'
        f'</div>'
        f'<div style="font-weight:700;color:#0F172A;margin-bottom:10px;">'
        f'<div style="margin-bottom:2px;">{html_lib.escape(str(term1_text))}</div>'
        f'<div>{"<br/>".join(html_lib.escape(ln) for ln in str(term2_text).splitlines() if ln.strip())}</div>'
        f'</div>'
        f'<div style="background:#F8FAFC;border:1px solid #E2E8F0;border-left:3px solid #15503F;border-radius:6px;padding:8px 12px;color:#0F172A;line-height:1.55;">'
        f'<div style="font-weight:700;">{html_lib.escape(str(bank_line1))}</div>'
        f'<div>{html_lib.escape(str(bank_line2))}</div>'
        f'<div>{html_lib.escape(str(bank_line3))}</div>'
        f'</div>'
        f'<div style="text-align:center;color:#D92B2B;font-weight:800;font-size:13.5px;margin-top:14px;letter-spacing:0.3px;">'
        f'{html_lib.escape(str(wishes_text))}'
        f'</div>'
        f'</div>'
        f'{sig_html}'
        f'</div>'
    )
    return out_html
@st.cache_resource
def get_quotation_font(size, bold=False, italic=False):
    """Tìm font có chân (Serif giống Times New Roman) hỗ trợ tiếng Việt đầy đủ (Regular/Bold/Italic)."""
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    if bold and italic:
        names = [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSerif-BoldItalic.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSerifBoldItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-BoldItalic.ttf",
            "C:/Windows/Fonts/timesbi.ttf",
        ]
    elif bold:
        names = [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSerif-Bold.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSerifBold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
            "C:/Windows/Fonts/timesbd.ttf",
        ]
    elif italic:
        names = [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSerif-Italic.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSerifItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf",
            "C:/Windows/Fonts/timesi.ttf",
        ]
    else:
        names = [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSerif.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
            "C:/Windows/Fonts/times.ttf",
        ]
    for p in names:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size), True
            except Exception:
                pass
    # Fallback sang NotoSans.ttf đi kèm dự án
    for p in [os.path.join(base_dir, "fonts", "NotoSans.ttf"), "NotoSans.ttf"]:
        if os.path.exists(p):
            return ImageFont.truetype(p, size), False
    return ImageFont.load_default(), False

def _wrap_text_lines(d, text, font, max_width):
    lines, curr = [], ""
    for w in str(text or "").split(" "):
        if not w:
            continue
        test = (curr + " " + w).strip()
        if (d.textbbox((0, 0), test, font=font)[2] - d.textbbox((0, 0), test, font=font)[0]) <= max_width:
            curr = test
        else:
            if curr:
                lines.append(curr)
            curr = w
    if curr:
        lines.append(curr)
    return lines or [""]

def _measure_lines_height(d, lines, font, line_spacing=6):
    if not lines:
        return 0
    total_h = 0
    for idx_l, l in enumerate(lines):
        bb = d.textbbox((0, 0), l or "A", font=font)
        total_h += (bb[3] - bb[1])
        if idx_l < len(lines) - 1:
            total_h += line_spacing
    return total_h

def _draw_text_styled(d, pos, text, font, fill, fake_bold=False):
    x, y = pos
    d.text((x, y), text, font=font, fill=fill)
    if fake_bold:
        d.text((x + 0.8, y), text, font=font, fill=fill)
        d.text((x, y + 0.4), text, font=font, fill=fill)

def _render_quotation_pil_page(
    comp_name, comp_addr, comp_hotline, effective_date_str, until_changed,
    customer_label, area_label, items_data, orientation,
    flow_text, term1_text, term2_text, bank_line1, bank_line2, bank_line3,
    wishes_text, show_signatures
):
    """Dựng 1 nguồn ảnh A4 200 DPI duy nhất cho cả Xem trước và Xuất PDF -> đảm bảo giống nhau tuyệt đối."""
    is_landscape = "Ngang" in orientation
    # Khổ A4 chuẩn 200 DPI: Dọc 1654x2339 px, Ngang 2339x1654 px
    W, H = (2339, 1654) if is_landscape else (1654, 2339)
    pad_x = 76
    inner_w = W - pad_x * 2

    f_comp, has_b_comp = get_quotation_font(31, bold=True)
    f_addr, has_b_addr = get_quotation_font(23, bold=True)
    f_title, has_b_title = get_quotation_font(42, bold=True)
    f_sub, has_bi_sub = get_quotation_font(23, bold=True, italic=True)
    f_th, has_b_th = get_quotation_font(22, bold=True)
    f_cell_b, has_b_cell = get_quotation_font(22, bold=True)
    f_cell, _ = get_quotation_font(22, bold=False)
    f_price, has_b_price = get_quotation_font(23, bold=True)
    f_flow, has_b_flow = get_quotation_font(22, bold=True)
    f_term, has_b_term = get_quotation_font(22, bold=True)
    f_bank, _ = get_quotation_font(22, bold=False)
    f_wish, has_b_wish = get_quotation_font(28, bold=True)

    has_ck = any(safe_str(it.get("chiet_khau")) not in ["", "0", "0%", "0đ"] for it in items_data)
    has_ctkm = any(safe_str(it.get("ctkm")) not in ["", "-"] for it in items_data)

    col_defs = [
        ("STT", int(inner_w * 0.07), "center"),
        ("SẢN PHẨM", int(inner_w * 0.35), "left"),
        ("HÌNH ẢNH", int(inner_w * 0.18), "center"),
        ("ĐƠN VỊ/THÙNG", int(inner_w * 0.18), "center"),
        ("GIÁ NPP KHU VỰC", int(inner_w * 0.22), "right"),
    ]
    if has_ck and has_ctkm:
        col_defs = [
            ("STT", int(inner_w * 0.06), "center"),
            ("SẢN PHẨM", int(inner_w * 0.28), "left"),
            ("HÌNH ẢNH", int(inner_w * 0.16), "center"),
            ("ĐƠN VỊ/THÙNG", int(inner_w * 0.13), "center"),
            ("GIÁ NPP KHU VỰC", int(inner_w * 0.15), "right"),
            ("CHIẾT KHẤU", int(inner_w * 0.10), "center"),
            ("CTKM", int(inner_w * 0.12), "center"),
        ]
    elif has_ck:
        col_defs = [
            ("STT", int(inner_w * 0.06), "center"),
            ("SẢN PHẨM", int(inner_w * 0.31), "left"),
            ("HÌNH ẢNH", int(inner_w * 0.17), "center"),
            ("ĐƠN VỊ/THÙNG", int(inner_w * 0.15), "center"),
            ("GIÁ NPP KHU VỰC", int(inner_w * 0.18), "right"),
            ("CHIẾT KHẤU", int(inner_w * 0.13), "center"),
        ]
    elif has_ctkm:
        col_defs = [
            ("STT", int(inner_w * 0.06), "center"),
            ("SẢN PHẨM", int(inner_w * 0.31), "left"),
            ("HÌNH ẢNH", int(inner_w * 0.17), "center"),
            ("ĐƠN VỊ/THÙNG", int(inner_w * 0.14), "center"),
            ("GIÁ NPP KHU VỰC", int(inner_w * 0.17), "right"),
            ("CTKM", int(inner_w * 0.15), "center"),
        ]

    diff_w = inner_w - sum(c[1] for c in col_defs)
    if diff_w != 0:
        first_title, first_w, first_al = col_defs[1]
        col_defs[1] = (first_title, max(160, first_w + diff_w), first_al)

    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)

    y = 58
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    for lp in ["logo.png", "2.png", os.path.join(base_dir, "logo.png"), os.path.join(base_dir, "2.png")]:
        if os.path.exists(lp):
            try:
                resample = getattr(Image, "Resampling", Image).LANCZOS
                lg = Image.open(lp).convert("RGBA")
                lg.thumbnail((200, 128), resample)
                img.paste(lg, (pad_x, y), lg)
                break
            except Exception:
                pass

    def _center_text(y_pos, txt, font_obj, fill_col, fake_bold=False, gap_after=14):
        bbox = d.textbbox((0, 0), txt, font=font_obj)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        x_pos = (W - tw) // 2
        _draw_text_styled(d, (x_pos, y_pos), txt, font_obj, fill_col, fake_bold=fake_bold)
        return y_pos + th + gap_after

    y = _center_text(y, safe_str(comp_name), f_comp, "#0F172A", fake_bold=(not has_b_comp), gap_after=12)
    y = _center_text(y, safe_str(comp_addr), f_addr, "#0F172A", fake_bold=(not has_b_addr), gap_after=10)
    y = _center_text(y, safe_str(comp_hotline), f_addr, "#0F172A", fake_bold=(not has_b_addr), gap_after=22)
    y = _center_text(y, "BẢNG GIÁ", f_title, "#0F172A", fake_bold=(not has_b_title), gap_after=12)
    eff_sub = f"(bảng giá có hiệu lực từ ngày {effective_date_str}{' đến khi có thay đổi' if until_changed else ''})"
    y = _center_text(y, eff_sub, f_sub, "#1E293B", fake_bold=(not has_bi_sub), gap_after=18)

    if customer_label or area_label:
        meta_parts = []
        if customer_label:
            meta_parts.append(f"Kính gửi: {customer_label}")
        if area_label:
            meta_parts.append(f"Khu vực: {area_label}")
        _draw_text_styled(d, (pad_x, y), "  |  ".join(meta_parts), f_addr, "#334155", fake_bold=False)
        y += 40

    y += 6
    # Header bảng: nền xanh lá nhạt #EBF5F0, viền xám nhạt #CBD5E1, căn giữa dọc & ngang
    th_h = 84
    cur_x = pad_x
    for col_title, cw, _ in col_defs:
        d.rectangle([cur_x, y, cur_x + cw, y + th_h], fill="#EBF5F0", outline="#CBD5E1", width=2)
        h_lines = _wrap_text_lines(d, col_title.replace("/", "/ "), f_th, cw - 16)
        h_lines = [ln.replace("/ ", "/") for ln in h_lines]
        tot_hh = _measure_lines_height(d, h_lines, f_th, line_spacing=6)
        ty = y + (th_h - tot_hh) // 2
        for hl in h_lines:
            bb = d.textbbox((0, 0), hl, font=f_th)
            _draw_text_styled(d, (cur_x + (cw - (bb[2] - bb[0])) // 2, ty), hl, f_th, "#0F172A", fake_bold=(not has_b_th))
            ty += (bb[3] - bb[1]) + 6
        cur_x += cw
    y += th_h

    # Các dòng sản phẩm: căn giữa dọc chuẩn, ảnh sắc nét 240x240
    for idx_q, it in enumerate(items_data, start=1):
        sp_txt = safe_str(it.get("ten_sp"))
        sp_col_w = col_defs[1][1] - 32
        sp_lines = _wrap_text_lines(d, sp_txt, f_cell_b, sp_col_w)
        sp_h = _measure_lines_height(d, sp_lines, f_cell_b, line_spacing=8)
        row_h_px = max(168, sp_h + 44)

        cur_x = pad_x
        for col_title, cw, _ in col_defs:
            d.rectangle([cur_x, y, cur_x + cw, y + row_h_px], fill="#FFFFFF", outline="#CBD5E1", width=2)
            if col_title == "STT":
                s_v = str(idx_q)
                bb = d.textbbox((0, 0), s_v, font=f_cell)
                d.text((cur_x + (cw - (bb[2] - bb[0])) // 2, y + (row_h_px - (bb[3] - bb[1])) // 2 - 2), s_v, font=f_cell, fill="#0F172A")
            elif col_title == "SẢN PHẨM":
                ty = y + (row_h_px - sp_h) // 2
                for sl in sp_lines:
                    bb = d.textbbox((0, 0), sl, font=f_cell_b)
                    _draw_text_styled(d, (cur_x + 16, ty), sl, f_cell_b, "#0F172A", fake_bold=(not has_b_cell))
                    ty += (bb[3] - bb[1]) + 8
            elif col_title == "HÌNH ẢNH":
                raw_im = get_local_product_pil_image(it.get("ma_sp", ""), size=(240, 240), radius=0)
                if raw_im is None and it.get("img_url"):
                    try:
                        r_img = requests.get(it["img_url"], timeout=10)
                        if r_img.status_code == 200 and r_img.content:
                            resample = getattr(Image, "Resampling", Image).LANCZOS
                            raw_im = Image.open(io.BytesIO(r_img.content)).convert("RGBA")
                            raw_im.thumbnail((240, 240), resample)
                    except Exception:
                        raw_im = None
                if raw_im is not None:
                    max_im_w = cw - 24
                    max_im_h = row_h_px - 22
                    iw, ih = raw_im.size
                    scale = min(max_im_w / max(1, iw), max_im_h / max(1, ih), 1.0)
                    nw, nh = max(1, int(iw * scale)), max(1, int(ih * scale))
                    if (nw, nh) != (iw, ih):
                        resample = getattr(Image, "Resampling", Image).LANCZOS
                        raw_im = raw_im.resize((nw, nh), resample)
                    px = cur_x + (cw - nw) // 2
                    py = y + (row_h_px - nh) // 2
                    img.paste(raw_im, (px, py), raw_im)
            elif col_title == "ĐƠN VỊ/THÙNG":
                u_v = safe_str(it.get("quy_cach")) or safe_str(it.get("dvt")) or "Thùng"
                u_lines = _wrap_text_lines(d, u_v, f_cell, cw - 20)
                uh = _measure_lines_height(d, u_lines, f_cell, line_spacing=6)
                ty = y + (row_h_px - uh) // 2
                for ul in u_lines:
                    bb = d.textbbox((0, 0), ul, font=f_cell)
                    d.text((cur_x + (cw - (bb[2] - bb[0])) // 2, ty), ul, font=f_cell, fill="#0F172A")
                    ty += (bb[3] - bb[1]) + 6
            elif col_title == "GIÁ NPP KHU VỰC":
                p_v = f"{float(it.get('gia_npp', 0) or 0):,.0f}".replace(",", ".")
                bb = d.textbbox((0, 0), p_v, font=f_price)
                _draw_text_styled(
                    d,
                    (cur_x + cw - (bb[2] - bb[0]) - 20, y + (row_h_px - (bb[3] - bb[1])) // 2 - 2),
                    p_v, f_price, "#0F172A", fake_bold=(not has_b_price)
                )
            elif col_title == "CHIẾT KHẤU":
                ck_v = safe_str(it.get("chiet_khau")) or "—"
                bb = d.textbbox((0, 0), ck_v, font=f_cell_b)
                _draw_text_styled(
                    d,
                    (cur_x + (cw - (bb[2] - bb[0])) // 2, y + (row_h_px - (bb[3] - bb[1])) // 2 - 2),
                    ck_v, f_cell_b, "#D92B2B", fake_bold=(not has_b_cell)
                )
            elif col_title == "CTKM":
                ct_v = safe_str(it.get("ctkm")) or "—"
                ct_lines = _wrap_text_lines(d, ct_v, f_cell_b, cw - 20)
                cth = _measure_lines_height(d, ct_lines, f_cell_b, line_spacing=6)
                ty = y + (row_h_px - cth) // 2
                for cl in ct_lines:
                    bb = d.textbbox((0, 0), cl, font=f_cell_b)
                    _draw_text_styled(d, (cur_x + (cw - (bb[2] - bb[0])) // 2, ty), cl, f_cell_b, "#15503F", fake_bold=(not has_b_cell))
                    ty += (bb[3] - bb[1]) + 6
            cur_x += cw
        y += row_h_px

    # Phần chân trang quy trình, điều khoản, STK và lời chúc
    y += 30
    if safe_str(flow_text):
        _draw_text_styled(d, (pad_x, y), "Quy trình", f_flow, "#D92B2B", fake_bold=(not has_b_flow))
        fl_lines = _wrap_text_lines(d, safe_str(flow_text), f_flow, inner_w - 165)
        for fl in fl_lines:
            bb = d.textbbox((0, 0), fl, font=f_flow)
            _draw_text_styled(d, (pad_x + 165, y), fl, f_flow, "#D92B2B", fake_bold=(not has_b_flow))
            y += (bb[3] - bb[1]) + 10
        y += 6

    for term_block in [term1_text, term2_text]:
        if safe_str(term_block):
            for raw_ln in str(term_block).splitlines():
                if raw_ln.strip():
                    t_lines = _wrap_text_lines(d, raw_ln.strip(), f_term, inner_w - 135)
                    for tl in t_lines:
                        bb = d.textbbox((0, 0), tl, font=f_term)
                        _draw_text_styled(d, (pad_x + 135, y), tl, f_term, "#0F172A", fake_bold=(not has_b_term))
                        y += (bb[3] - bb[1]) + 10

    y += 18
    for b_l in [bank_line1, bank_line2, bank_line3]:
        if safe_str(b_l):
            d.text((pad_x + 175, y), safe_str(b_l), font=f_bank, fill="#0F172A")
            bb = d.textbbox((0, 0), safe_str(b_l), font=f_bank)
            y += (bb[3] - bb[1]) + 12

    if safe_str(wishes_text):
        y += 22
        y = _center_text(y, safe_str(wishes_text), f_wish, "#D92B2B", fake_bold=(not has_b_wish), gap_after=18)

    if show_signatures:
        y += 24
        _draw_text_styled(d, (pad_x + 140, y), "ĐẠI DIỆN CÔNG TY TNHH VIFEX", f_addr, "#0F172A", fake_bold=(not has_b_addr))
        _draw_text_styled(d, (W - pad_x - 460, y), "ĐẠI DIỆN NHÀ PHÂN PHỐI", f_addr, "#0F172A", fake_bold=(not has_b_addr))

    return img

def generate_quotation_pdf_bytes(
    comp_name, comp_addr, comp_hotline, effective_date_str, until_changed,
    customer_label, area_label, items_data, orientation="A4 Dọc (Portrait)",
    flow_text="", term1_text="", term2_text="", bank_line1="", bank_line2="", bank_line3="",
    wishes_text="", show_signatures=False
):
    """Xuất PDF báo giá chuẩn A4 (200 DPI) từ đúng 1 nguồn ảnh duy nhất giống hệt bản xem trước."""
    img = _render_quotation_pil_page(
        comp_name, comp_addr, comp_hotline, effective_date_str, until_changed,
        customer_label, area_label, items_data, orientation,
        flow_text, term1_text, term2_text, bank_line1, bank_line2, bank_line3,
        wishes_text, show_signatures
    )
    pdf_out = io.BytesIO()
    img.save(pdf_out, format="PDF", resolution=200.0)
    return pdf_out.getvalue()

def generate_quotation_excel_bytes(
    comp_name, comp_addr, comp_hotline, effective_date_str, until_changed,
    customer_label, area_label, items_data, orientation="A4 Dọc (Portrait)",
    flow_text="", term1_text="", term2_text="", bank_line1="", bank_line2="", bank_line3="",
    wishes_text="", show_signatures=False
):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bao_gia_VIFEX"

    has_ck = any(safe_str(it.get("chiet_khau")) not in ["", "0", "0%", "0đ"] for it in items_data)
    has_ctkm = any(safe_str(it.get("ctkm")) not in ["", "-"] for it in items_data)
    headers = ["STT", "SẢN PHẨM", "HÌNH ẢNH", "ĐƠN VỊ/THÙNG", "GIÁ NPP KHU VỰC"]
    if has_ck:
        headers.append("CHIẾT KHẤU")
    if has_ctkm:
        headers.append("CTKM")
    last_col_letter = get_column_letter(len(headers))

    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    for lp in ["logo.png", "2.png", os.path.join(base_dir, "logo.png"), os.path.join(base_dir, "2.png")]:
        if os.path.exists(lp):
            try:
                xl_logo = XLImage(lp)
                xl_logo.width = 88
                xl_logo.height = 56
                ws.add_image(xl_logo, "A1")
                break
            except Exception:
                pass

    f_hdr = Font(name="Times New Roman", size=11, bold=True)
    f_title = Font(name="Times New Roman", size=15, bold=True)
    f_sub = Font(name="Times New Roman", size=10, italic=True, bold=True)
    f_th = Font(name="Times New Roman", size=10, bold=True, color="0F172A")
    f_cell = Font(name="Times New Roman", size=10)
    f_cell_b = Font(name="Times New Roman", size=10, bold=True)
    f_red_b = Font(name="Times New Roman", size=10, bold=True, color="D92B2B")

    ws.merge_cells(f"B1:{last_col_letter}1"); ws["B1"] = comp_name; ws["B1"].font = f_hdr; ws["B1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"B2:{last_col_letter}2"); ws["B2"] = comp_addr; ws["B2"].font = f_hdr; ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f"B3:{last_col_letter}3"); ws["B3"] = comp_hotline; ws["B3"].font = f_hdr; ws["B3"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(f"A4:{last_col_letter}4"); ws["A4"] = "BẢNG GIÁ"; ws["A4"].font = f_title; ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24
    eff_sub = f"(bảng giá có hiệu lực từ ngày {effective_date_str}{' đến khi có thay đổi' if until_changed else ''})"
    ws.merge_cells(f"A5:{last_col_letter}5"); ws["A5"] = eff_sub; ws["A5"].font = f_sub; ws["A5"].alignment = Alignment(horizontal="center", vertical="center")

    cur_row = 6
    if customer_label or area_label:
        parts_m = []
        if customer_label: parts_m.append(f"Kính gửi: {customer_label}")
        if area_label: parts_m.append(f"Khu vực: {area_label}")
        ws.merge_cells(f"A{cur_row}:{last_col_letter}{cur_row}")
        ws[f"A{cur_row}"] = " | ".join(parts_m)
        ws[f"A{cur_row}"].font = f_cell_b
        cur_row += 1

    gray_side = Side(border_style="thin", color="CBD5E1")
    grid_border = Border(left=gray_side, right=gray_side, top=gray_side, bottom=gray_side)
    th_fill = PatternFill(start_color="EBF5F0", end_color="EBF5F0", fill_type="solid")

    ws.row_dimensions[cur_row].height = 28
    for c_i, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=cur_row, column=c_i, value=h_text)
        cell.font = f_th
        cell.fill = th_fill
        cell.border = grid_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    cur_row += 1
    for idx_q, it in enumerate(items_data, start=1):
        ws.row_dimensions[cur_row].height = 58
        unit_disp = safe_str(it.get("quy_cach")) or safe_str(it.get("dvt")) or "Thùng"
        vals = [idx_q, safe_str(it.get("ten_sp")), "", unit_disp, float(it.get("gia_npp", 0) or 0)]
        if has_ck:
            vals.append(safe_str(it.get("chiet_khau")) or "—")
        if has_ctkm:
            vals.append(safe_str(it.get("ctkm")) or "—")

        for c_i, v_cell in enumerate(vals, start=1):
            c = ws.cell(row=cur_row, column=c_i, value=v_cell)
            c.border = grid_border
            c.font = f_cell_b if c_i in [2, 5] else f_cell
            if c_i == 1 or (c_i >= 4 and c_i != 5):
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_i == 2:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif c_i == 5:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0"

        pil_im = get_local_product_pil_image(it.get("ma_sp", ""), size=(180, 180), radius=0)
        if pil_im is not None:
            im_buf = io.BytesIO()
            pil_im.save(im_buf, format="PNG")
            im_buf.seek(0)
            xl_im = XLImage(im_buf)
            xl_im.width = 62
            xl_im.height = 62
            ws.add_image(xl_im, f"C{cur_row}")

        cur_row += 1

    cur_row += 1
    ws[f"A{cur_row}"] = "Quy trình"
    ws[f"A{cur_row}"].font = f_red_b
    ws.merge_cells(f"B{cur_row}:{last_col_letter}{cur_row}")
    ws[f"B{cur_row}"] = flow_text
    ws[f"B{cur_row}"].font = f_red_b
    cur_row += 1

    _all_term_lines = []
    for _t_src in [term1_text, term2_text]:
        for _t_sub in str(_t_src or "").splitlines():
            if _t_sub.strip():
                _all_term_lines.append(_t_sub.strip())
    for t_line in _all_term_lines:
        ws.merge_cells(f"B{cur_row}:{last_col_letter}{cur_row}")
        ws[f"B{cur_row}"] = t_line
        ws[f"B{cur_row}"].font = f_cell_b
        cur_row += 1

    cur_row += 1
    for b_line in [bank_line1, bank_line2, bank_line3]:
        if safe_str(b_line):
            ws.merge_cells(f"B{cur_row}:{last_col_letter}{cur_row}")
            ws[f"B{cur_row}"] = b_line
            ws[f"B{cur_row}"].font = f_cell
            cur_row += 1

    if safe_str(wishes_text):
        cur_row += 1
        ws.merge_cells(f"A{cur_row}:{last_col_letter}{cur_row}")
        ws[f"A{cur_row}"] = wishes_text
        ws[f"A{cur_row}"].font = Font(name="Times New Roman", size=12, bold=True, color="D92B2B")
        ws[f"A{cur_row}"].alignment = Alignment(horizontal="center", vertical="center")
        cur_row += 1

    if show_signatures:
        cur_row += 1
        ws.merge_cells(f"A{cur_row}:B{cur_row}")
        ws[f"A{cur_row}"] = "ĐẠI DIỆN CÔNG TY TNHH VIFEX"
        ws[f"A{cur_row}"].font = f_cell_b
        ws[f"A{cur_row}"].alignment = Alignment(horizontal="center")
        ws.merge_cells(f"D{cur_row}:{last_col_letter}{cur_row}")
        ws[f"D{cur_row}"] = "ĐẠI DIỆN NHÀ PHÂN PHỐI"
        ws[f"D{cur_row}"].font = f_cell_b
        ws[f"D{cur_row}"].alignment = Alignment(horizontal="center")

    col_w_map = {1: 8, 2: 36, 3: 16, 4: 18, 5: 18, 6: 16, 7: 22}
    for ci in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = col_w_map.get(ci, 18)

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if "Ngang" in orientation else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()

if nav in ["Trang chủ", "🏠 Trang chủ"]:
    if don_hang_df.empty:
        banner("Xin chào, Coco!", subtitle="Chưa có đơn hàng nào trong hệ thống", show_new_btn=True)
        st.info("Chưa có đơn hàng nào.")
    else:
        # Thanh trên cùng: Tiêu đề trái | Nút Tạo đơn mới phải
        h_top1, h_top2 = st.columns([3.5, 1.0])
        h_top1.markdown(
            '<div style="font-size:13.5px;font-weight:700;color:#15503F;padding-top:10px;">🏠 TỔNG QUAN VẬN HÀNH • VIFEX OMS</div>',
            unsafe_allow_html=True
        )
        with h_top2:
            with st.container(key="btn_header_new_order"):
                if st.button("➕ Tạo đơn mới", key="top_cta_new", use_container_width=True):
                    st.session_state.nav = "Lên đơn"
                    st.rerun()

        # Thanh bộ lọc 4 cột kiểu SaaS: Chọn Năm | Xem chu kỳ theo | Chọn Tháng/Quý | Khu vực doanh số
        home_year_opts, home_kv_opts = get_year_and_region_options(don_hang_df["Ngay_len_don"], khach_hang_df)
        with st.container(border=True):
            hf1, hf2, hf3, hf4 = st.columns(4)
            sel_home_year = hf1.selectbox("Chọn Năm", home_year_opts, index=0, key="home_f_year")
            sel_home_mode = hf2.selectbox("Xem chu kỳ theo", ["Theo Tháng", "Theo Quý"], index=0, key="home_f_mode")
            if sel_home_mode == "Theo Tháng":
                sub_opts_home = ["Tất cả (mặc định)"] + [f"Tháng {m}" for m in range(1, 13)]
                sel_home_sub = hf3.selectbox("Chọn Tháng", sub_opts_home, index=0, key="home_f_month")
            else:
                sub_opts_home = ["Tất cả (mặc định)"] + [f"Quý {q}" for q in range(1, 5)]
                sel_home_sub = hf3.selectbox("Chọn Quý", sub_opts_home, index=0, key="home_f_quarter")
            sel_home_kv = hf4.selectbox("Khu vực doanh số", home_kv_opts, index=0, key="home_f_kv")

        home_dh_df = apply_structured_period_and_region(
            don_hang_df, don_hang_df["Ngay_len_don"], khach_hang_df,
            sel_home_year, sel_home_mode, sel_home_sub, sel_home_kv
        )

        pending_delivery = home_dh_df[home_dh_df["Trang_thai_Don"].isin(["Lên đơn", "Gửi kho", "Đang giao"])]
        counts_order = home_dh_df["Trang_thai_Don"].value_counts()
        counts_pay = home_dh_df["Trang_thai_TT"].value_counts()

        tot_orders_all = len(home_dh_df)
        cnt_len_don = int(counts_order.get("Lên đơn", 0))
        cnt_gui_kho = int(counts_order.get("Gửi kho", 0))
        cnt_dang_giao = int(counts_order.get("Đang giao", 0))
        cnt_da_giao = int(counts_order.get("Đã giao", 0))
        cnt_ops = len(pending_delivery)

        cnt_unpaid = int(counts_pay.get("Chưa thanh toán", 0)) + int(counts_pay.get("Chưa TT - Nháp", 0)) + int(counts_pay.get("Chưa TT - Đã VAT", 0))
        cnt_paid = max(0, tot_orders_all - cnt_unpaid)
        pct_done = int(round((cnt_da_giao / tot_orders_all) * 100)) if tot_orders_all else 0
        pct_paid = int(round((cnt_paid / tot_orders_all) * 100)) if tot_orders_all else 0
        pct_unpaid = int(round((cnt_unpaid / tot_orders_all) * 100)) if tot_orders_all else 0

        # Tính tổng giá trị đơn hàng hợp lệ nhanh từ _ORDER_TOTAL_MAP theo kỳ đang chọn
        valid_mask_home = home_dh_df["Trang_thai_Don"].isin(["Gửi kho", "Đang giao", "Đã giao"]) | home_dh_df["Trang_thai_TT"].astype(str).str.startswith("TT -")
        valid_ids = home_dh_df.loc[valid_mask_home, "Ma_don"].astype(str).str.strip().tolist()
        total_rev_home = sum(_ORDER_TOTAL_MAP.get(md, 0.0) for md in valid_ids)
        period_badge_txt = format_period_label(sel_home_year, sel_home_mode, sel_home_sub, sel_home_kv)

        # HERO BANNER GLASSMORPHISM (4 THẺ KÍNH MỜ BẤM ĐƯỢC ĐỂ LỌC TRỰC TIẾP)
        with st.container(key="nexa_hero_box"):
            st.markdown(
                f'<div class="nexa-hero-top">'
                f'<div>'
                f'<div class="nexa-hero-label">Xin chào, Coco • Doanh thu ghi nhận ({period_badge_txt})</div>'
                f'<div class="nexa-hero-balance">{money(total_rev_home)}</div>'
                f'<div class="nexa-hero-sub">Hiện có <b>{cnt_ops} đơn đang vận hành</b> trên tổng số <b>{tot_orders_all} đơn</b> • <i>Bấm vào từng thẻ bên dưới để lọc nhanh</i></div>'
                f'</div>'
                f'</div>',
                unsafe_allow_html=True
            )
            with st.container(key="hero_kpi_grid"):
                hk_cols = st.columns(4)
                hero_cards = [
                    ("all", "Tổng đơn hàng", tot_orders_all, "Hệ thống", "#0F172A", "nexa-pill-g", "active-green"),
                    ("ops", "Đang vận hành", cnt_ops, "Đang xử lý", "#15503F", "nexa-pill-g", "active-green"),
                    ("done", "Đã giao xong", cnt_da_giao, f"{pct_done}%", "#15503F", "nexa-pill-g", "active-green"),
                    ("unpaid", "Chờ thanh toán", cnt_unpaid, f"{pct_unpaid}% nợ", "#D92B2B", "nexa-pill-r", "active-red"),
                ]
                for idx_hk, (hk_val, hk_title, hk_num, hk_badge, hk_color, hk_pill_cls, hk_act_cls) in enumerate(hero_cards):
                    is_hk_act = (st.session_state.home_filter_category == "hero" and st.session_state.home_filter_value == hk_val)
                    card_cls = f"nexa-glass-card {hk_act_cls}" if is_hk_act else "nexa-glass-card"
                    check_mark = " ✓" if is_hk_act else ""
                    with hk_cols[idx_hk]:
                        st.markdown(
                            f'<div class="{card_cls}">'
                            f'<div class="nexa-glass-title">{hk_title}{check_mark}</div>'
                            f'<div class="nexa-glass-row">'
                            f'<span class="nexa-glass-val" style="color:{hk_color};">{hk_num}</span>'
                            f'<span class="{hk_pill_cls}">{hk_badge}</span>'
                            f'</div></div>',
                            unsafe_allow_html=True
                        )
                        with st.container(key=f"btn_hero_kpi_{hk_val}"):
                            if st.button(hk_title, key=f"act_hero_kpi_{hk_val}", use_container_width=True):
                                st.session_state.home_filter_category = None if is_hk_act else "hero"
                                st.session_state.home_filter_value = None if is_hk_act else hk_val
                                st.session_state.selected_order = None
                                st.rerun()

        # BỐ CỤC 2 CỘT CHÍNH (TRÁI 1 : PHẢI 1.45 - CĂN LỀ THẲNG HÀNG GIỐNG NEXABANK)
        col_left, col_right = st.columns([1.05, 1.45], gap="medium")

        with col_left:
            # 1. Lưới nút lọc nhanh 2x2: Tiến độ vận hành (Gradient chuyển màu theo tiến độ)
            with st.container(border=True):
                with st.container(key="home_order_grid"):
                    st.markdown("<div style='font-size:13.5px;font-weight:700;color:#0F172A;margin-bottom:8px;'>📦 Tiến độ vận hành</div>", unsafe_allow_html=True)
                    or1 = st.columns(2)
                    or2 = st.columns(2)
                    order_btns = [
                        ("Lên đơn", "📝", "o_len_don", cnt_len_don, or1[0]),
                        ("Gửi kho", "🏭", "o_gui_kho", cnt_gui_kho, or1[1]),
                        ("Đang giao", "🚚", "o_dang_giao", cnt_dang_giao, or2[0]),
                        ("Đã giao", "✅", "o_da_giao", cnt_da_giao, or2[1]),
                    ]
                    for name, ico, ckey, cnt, target_col in order_btns:
                        act = (st.session_state.home_filter_category == "order" and st.session_state.home_filter_value == name)
                        btn_label = f"{ico} {name} ({cnt})  {'✓' if act else '›'}"
                        with target_col:
                            with st.container(key=ckey):
                                if st.button(btn_label, key=f"btn_act_o_{name}", type="primary" if act else "secondary", use_container_width=True):
                                    st.session_state.home_filter_category = None if act else "order"
                                    st.session_state.home_filter_value = None if act else name
                                    st.session_state.selected_order = None
                                    st.rerun()

            # 2. Thẻ lọc nhanh Thanh toán & Hóa đơn VAT (Gradient theo trạng thái công nợ -> hoàn tất)
            with st.container(border=True):
                st.markdown("<div style='font-size:13.5px;font-weight:700;color:#0F172A;margin-bottom:8px;'>💳 Thanh toán & Hóa đơn VAT</div>", unsafe_allow_html=True)
                with st.container(key="home_pay_grid"):
                    pay_items = [
                        ("Chưa thanh toán", "🔴 Chưa TT", "p_chua_tt_0", int(counts_pay.get('Chưa thanh toán', 0))),
                        ("Chưa TT - Nháp", "🧾 Chưa TT - Nháp", "p_chua_tt_1", int(counts_pay.get('Chưa TT - Nháp', 0))),
                        ("Chưa TT - Đã VAT", "📄 Chưa TT - Đã VAT", "p_chua_tt_2", int(counts_pay.get('Chưa TT - Đã VAT', 0))),
                        ("TT - Chưa VAT", "🟡 TT - Chưa VAT", "p_tt_3", int(counts_pay.get('TT - Chưa VAT', 0))),
                        ("TT - Nháp VAT", "🟠 TT - Nháp VAT", "p_tt_4", int(counts_pay.get('TT - Nháp VAT', 0))),
                        ("TT - không VAT", "🟢 TT - không VAT", "p_tt_5", int(counts_pay.get('TT - không VAT', 0))),
                        ("TT - Đã VAT", "✅ TT - Đã VAT (Hoàn tất)", "p_tt_6", int(counts_pay.get('TT - Đã VAT', 0))),
                    ]
                    for idx_p in range(0, 6, 2):
                        p_cols = st.columns(2)
                        for j_p in range(2):
                            full, short, ckey, cnt = pay_items[idx_p + j_p]
                            act = (st.session_state.home_filter_category == "pay" and st.session_state.home_filter_value == full)
                            with p_cols[j_p]:
                                with st.container(key=ckey):
                                    if st.button(f"{short} ({cnt})", key=f"btn_act_p_{idx_p + j_p}", type="primary" if act else "secondary", use_container_width=True):
                                        st.session_state.home_filter_category = None if act else "pay"
                                        st.session_state.home_filter_value = None if act else full
                                        st.session_state.selected_order = None
                                        st.rerun()
                    # Nút hoàn tất cuối cùng trải ngang cân đối toàn khung
                    full_last, short_last, ckey_last, cnt_last = pay_items[6]
                    act_last = (st.session_state.home_filter_category == "pay" and st.session_state.home_filter_value == full_last)
                    with st.container(key=ckey_last):
                        if st.button(f"{short_last} ({cnt_last})", key="btn_act_p_6", type="primary" if act_last else "secondary", use_container_width=True):
                            st.session_state.home_filter_category = None if act_last else "pay"
                            st.session_state.home_filter_value = None if act_last else full_last
                            st.session_state.selected_order = None
                            st.rerun()

        with col_right:
            # 1. Thẻ Vòng cung tiến độ (SVG Semi-circle Gauge giống mẫu Spending Limit)
            arc_len = 220
            done_dash = round(arc_len * (pct_done / 100.0), 1)
            with st.container(border=True):
                st.markdown(
                    f'<div class="nexa-gauge-wrap">'
                    f'<div class="nexa-gauge-left">'
                    f'<div class="nexa-gauge-title">Tỷ lệ hoàn tất giao hàng</div>'
                    f'<div class="nexa-gauge-pct">{pct_done}%</div>'
                    f'<div class="nexa-gauge-sub">Đã giao <b>{cnt_da_giao}/{tot_orders_all}</b> đơn • Đã thanh toán <b>{pct_paid}%</b></div>'
                    f'<div class="nexa-gauge-legend">'
                    f'<span><span class="nexa-dot" style="background:#15503F;"></span>Đã giao ({cnt_da_giao})</span>'
                    f'<span><span class="nexa-dot" style="background:#D97706;"></span>Đang giao ({cnt_dang_giao})</span>'
                    f'<span><span class="nexa-dot" style="background:#D92B2B;"></span>Chờ xuất ({cnt_len_don + cnt_gui_kho})</span>'
                    f'</div>'
                    f'</div>'
                    f'<div style="width:175px;text-align:center;">'
                    f'<svg viewBox="0 0 180 105" width="175" height="102">'
                    f'<path d="M 20 90 A 70 70 0 0 1 160 90" fill="none" stroke="#E8EEF2" stroke-width="14" stroke-linecap="round"/>'
                    f'<path d="M 20 90 A 70 70 0 0 1 160 90" fill="none" stroke="#15503F" stroke-width="14" stroke-linecap="round" stroke-dasharray="{done_dash} {arc_len}"/>'
                    f'<text x="90" y="70" text-anchor="middle" font-size="11" fill="#64748B" font-weight="600">Đã thanh toán</text>'
                    f'<text x="90" y="90" text-anchor="middle" font-size="18" fill="#0F172A" font-weight="800">{pct_paid}%</text>'
                    f'</svg>'
                    f'</div>'
                    f'</div>',
                    unsafe_allow_html=True
                )

            # 2. Thẻ Danh sách đơn hàng (phẳng, gọn, căn lề chuẩn giống Transactions)
            UNPAID_PAY_STATES = ["Chưa thanh toán", "Chưa TT - Nháp", "Chưa TT - Đã VAT"]
            OPS_ORDER_STATES = ["Lên đơn", "Gửi kho", "Đang giao"]
            disp_df = home_dh_df.sort_values("Ma_don", ascending=False).copy()
            list_title = "Đơn hàng gần đây"
            handoff_ost = []
            handoff_pst = []

            if st.session_state.home_filter_category == "hero":
                hv = st.session_state.home_filter_value
                if hv == "all":
                    list_title = f"Tất cả đơn hệ thống ({len(disp_df)})"
                elif hv == "ops":
                    disp_df = disp_df[disp_df["Trang_thai_Don"].isin(OPS_ORDER_STATES)]
                    list_title = f"Đang vận hành ({len(disp_df)})"
                    handoff_ost = list(OPS_ORDER_STATES)
                elif hv == "done":
                    disp_df = disp_df[disp_df["Trang_thai_Don"] == "Đã giao"]
                    list_title = f"Đã giao xong ({len(disp_df)})"
                    handoff_ost = ["Đã giao"]
                elif hv == "unpaid":
                    disp_df = disp_df[disp_df["Trang_thai_TT"].isin(UNPAID_PAY_STATES)]
                    list_title = f"Chờ thanh toán ({len(disp_df)})"
                    handoff_pst = list(UNPAID_PAY_STATES)
            elif st.session_state.home_filter_category == "order":
                disp_df = disp_df[disp_df["Trang_thai_Don"] == st.session_state.home_filter_value]
                list_title = f"Lọc giao hàng: {st.session_state.home_filter_value} ({len(disp_df)})"
                handoff_ost = [st.session_state.home_filter_value]
            elif st.session_state.home_filter_category == "pay":
                disp_df = disp_df[disp_df["Trang_thai_TT"] == st.session_state.home_filter_value]
                list_title = f"Lọc thanh toán: {st.session_state.home_filter_value} ({len(disp_df)})"
                handoff_pst = [st.session_state.home_filter_value]

            total_matched_home = len(disp_df)
            HOME_FILTER_LIMIT = 12 if st.session_state.home_filter_category else 6
            shown_home_df = disp_df.head(HOME_FILTER_LIMIT)

            def _jump_to_orders_with_filter():
                st.session_state["f_oq"] = ""
                st.session_state["f_time"] = "Tất cả"
                st.session_state["f_npp"] = "Tất cả"
                st.session_state["f_sale_o"] = "Tất cả"
                st.session_state["f_ost"] = handoff_ost
                st.session_state["f_pst"] = handoff_pst
                st.session_state.selected_order = None
                st.session_state.nav = "Đơn hàng"
                st.rerun()

            with st.container(border=True):
                if st.session_state.home_filter_category:
                    ch1, ch2, ch3 = st.columns([2.2, 1.35, 0.85])
                    ch1.markdown(f"<div style='font-size:14.5px;font-weight:700;color:#0F172A;padding-top:4px;'>📋 {list_title}</div>", unsafe_allow_html=True)
                    if ch2.button("📦 Tab Đơn hàng", key="btn_open_orders_filtered", use_container_width=True):
                        _jump_to_orders_with_filter()
                    if ch3.button("✖ Bỏ lọc", key="btn_clear_hf", use_container_width=True):
                        st.session_state.home_filter_category = st.session_state.home_filter_value = st.session_state.selected_order = None
                        st.rerun()
                else:
                    ch1, ch2 = st.columns([3.0, 1.0])
                    ch1.markdown(f"<div style='font-size:14.5px;font-weight:700;color:#0F172A;padding-top:4px;'>📋 {list_title}</div>", unsafe_allow_html=True)
                    if ch2.button("Xem tất cả", key="btn_see_all_home", use_container_width=True):
                        _jump_to_orders_with_filter()

                if shown_home_df.empty:
                    st.info("Không có đơn hàng nào trong nhóm này.")
                else:
                    for idx_h, (_, r) in enumerate(shown_home_df.iterrows()):
                        if idx_h > 0:
                            st.markdown('<div class="tx-row-divider"></div>', unsafe_allow_html=True)
                        kh_info = get_kh_dict_fast(safe_str(r.get("Ma_KH")))
                        ten_npp_disp = safe_str(kh_info.get("Ten_NPP")) or safe_str(r.get("Ma_KH")) or "Chưa có tên NPP"
                        is_exp = (st.session_state.selected_order == r["Ma_don"])
                        cl, cm, cr = st.columns([1.75, 1.5, 0.72], vertical_alignment="center")
                        cl.markdown(f'<div class="order-code-compact">{r["Ma_don"]}</div><div class="order-cust-compact">{ten_npp_disp}</div>', unsafe_allow_html=True)
                        cm.markdown(
                            f'<div>{order_status_badge_html(r.get("Trang_thai_Don"))} {payment_status_badge_html(r.get("Trang_thai_TT"))}</div>'
                            f'<div class="order-value-compact" style="margin-top:2px;">{money(order_total(r["Ma_don"]))}</div>',
                            unsafe_allow_html=True
                        )
                        if cr.button("Đóng" if is_exp else "Chi tiết", key=f"hview_{r['Ma_don']}", use_container_width=True):
                            st.session_state.selected_order = None if is_exp else r["Ma_don"]
                            st.rerun()
                        if is_exp:
                            render_order_detail_inline(r["Ma_don"])

                    if st.session_state.home_filter_category and total_matched_home > HOME_FILTER_LIMIT:
                        st.markdown('<div class="tx-row-divider"></div>', unsafe_allow_html=True)
                        st.caption(f"Đang hiển thị **{HOME_FILTER_LIMIT}/{total_matched_home}** đơn mới nhất trong nhóm lọc.")
                        if st.button(f"📦 Xem đủ {total_matched_home} đơn ở tab Đơn hàng (lọc sâu & xuất Excel)", key="btn_more_to_orders", use_container_width=True):
                            _jump_to_orders_with_filter()

elif nav in ["Đơn hàng", "📦 Đơn hàng"]:
    banner("Danh sách đơn hàng")
    time_options = ["Tất cả"]
    if not don_hang_df.empty:
        valid_dates = pd.to_datetime(don_hang_df["Ngay_len_don"].dropna(), errors="coerce").dropna()
        for m in valid_dates.dt.to_period("M").drop_duplicates().sort_values(ascending=False): time_options.append(f"Tháng {m.month:02d}/{m.year}")
        for y in valid_dates.dt.year.drop_duplicates().sort_values(ascending=False):
            if f"Năm {y}" not in time_options: time_options.append(f"Năm {y}")

    list_npp = ["Tất cả"] + sorted([str(x).strip() for x in khach_hang_df["Ten_NPP"].dropna().unique() if str(x).strip()])
    list_sale_o = ["Tất cả"]
    if "Ten_NV" in nhan_vien_df.columns:
        list_sale_o += sorted([str(x).strip() for x in nhan_vien_df["Ten_NV"].dropna().unique() if str(x).strip()])

    with st.container(border=True):
        f1, f2, f3 = st.columns(3)
        search_order_q = f1.text_input("Tìm kiếm đơn hàng", "", placeholder="Nhập mã đơn, tên NPP, ghi chú...", key="f_oq")
        filter_time = f2.selectbox("Khoảng thời gian", time_options, key="f_time")
        npp_multi_opts = sorted([str(x).strip() for x in khach_hang_df["Ten_NPP"].dropna().unique() if str(x).strip()])
        st.markdown("""
        <style>
        div[class*="st-key-f_npp_multi"] div[data-baseweb="tag"] {
            background-color: #FFFFFF !important;
            border: 1px solid #CBD5E1 !important;
            color: #0F172A !important;
            border-radius: 6px !important;
        }
        div[class*="st-key-f_npp_multi"] div[data-baseweb="tag"] span {
            color: #0F172A !important;
        }
        </style>
        """, unsafe_allow_html=True)
        filter_npp = f3.multiselect("Nhà phân phối", npp_multi_opts, default=[], placeholder="Tất cả NPP", key="f_npp_multi")

        f4, f5, f6 = st.columns(3)
        filter_order_st = f4.multiselect("Tiến độ giao hàng", ORDER_STATUSES, default=[], placeholder="Tất cả tiến độ", key="f_ost")
        filter_pay_st = f5.multiselect("Thanh toán & VAT", PAYMENT_STATUSES, default=[], placeholder="Tất cả trạng thái TT", key="f_pst")
        filter_sale_o = f6.selectbox("Nhân viên Sale", list_sale_o, key="f_sale_o")

    view_df = don_hang_df.copy()
    if filter_order_st: view_df = view_df[view_df["Trang_thai_Don"].isin(filter_order_st)]
    if filter_pay_st: view_df = view_df[view_df["Trang_thai_TT"].isin(filter_pay_st)]
    if filter_time != "Tất cả" and not view_df.empty:
        v_dates = pd.to_datetime(view_df["Ngay_len_don"], errors="coerce")
        if filter_time.startswith("Tháng "):
            m_v, y_v = map(int, filter_time.replace("Tháng ", "").strip().split("/"))
            view_df = view_df[(v_dates.dt.month == m_v) & (v_dates.dt.year == y_v)]
        elif filter_time.startswith("Năm "):
            view_df = view_df[v_dates.dt.year == int(filter_time.replace("Năm ", "").strip())]
    if filter_npp and not view_df.empty:
        selected_npp_list = filter_npp if isinstance(filter_npp, list) else [filter_npp]
        matching_kh_ids = khach_hang_df[khach_hang_df["Ten_NPP"].isin(selected_npp_list)]["Ma_KH"].dropna().tolist()
        view_df = view_df[view_df["Ma_KH"].isin(matching_kh_ids)]
    if filter_sale_o != "Tất cả" and not view_df.empty and "Ten_NV" in nhan_vien_df.columns:
        s_m = nhan_vien_df[nhan_vien_df["Ten_NV"] == filter_sale_o]
        if not s_m.empty:
            ma_nv_o = str(s_m.iloc[0]["Ma_NV"]).strip()
            view_df = view_df[view_df["Sale_phu_trach"].astype(str).str.strip() == ma_nv_o]
    if search_order_q.strip() and not view_df.empty:
        q_low = search_order_q.strip().lower()
        kh_name_map = {str(k).strip().lower(): safe_str(v.get("Ten_NPP")).lower() for k, v in _KH_LOOKUP_MAP.items()}
        mask_q = (
            view_df["Ma_don"].astype(str).str.lower().str.contains(q_low, na=False)
            | view_df["Ma_KH"].astype(str).str.strip().str.lower().map(kh_name_map).fillna("").str.contains(q_low, na=False)
            | view_df.get("Ghi_chu_thanh_toan", pd.Series("", index=view_df.index)).astype(str).str.lower().str.contains(q_low, na=False)
        )
        view_df = view_df[mask_q]

    view_df = view_df.sort_values("Ma_don", ascending=False)
    if "orders_show_limit" not in st.session_state:
        st.session_state.orders_show_limit = 20

    if not view_df.empty:
        exp_orders = view_df.copy().merge(khach_hang_df[["Ma_KH", "Ten_NPP"]], on="Ma_KH", how="left")
        if "Ma_NV" in nhan_vien_df.columns and "Ten_NV" in nhan_vien_df.columns:
            exp_orders = exp_orders.merge(nhan_vien_df[["Ma_NV", "Ten_NV"]], left_on="Sale_phu_trach", right_on="Ma_NV", how="left")
            sale_vals = exp_orders["Ten_NV"].fillna(exp_orders["Sale_phu_trach"]).fillna("")
        else: sale_vals = exp_orders["Sale_phu_trach"].fillna("")

        out_df = pd.DataFrame({
            "Mã đơn": exp_orders["Ma_don"],
            "Ngày lên đơn": exp_orders["Ngay_len_don"].astype(str),
            "Nhà phân phối": exp_orders["Ten_NPP"].fillna("Chưa có NPP"),
            "Nhân viên Sale": sale_vals,
            "Nhóm danh mục": exp_orders["Ma_don"].apply(order_categories),
            "Số lượng": exp_orders["Ma_don"].apply(order_total_quantity),
            "Tổng tiền sau CK (VNĐ)": exp_orders["Ma_don"].apply(order_total),
            "Trạng thái thanh toán": exp_orders["Trang_thai_TT"].fillna("Chưa thanh toán"),
            "Ghi chú": exp_orders["Ghi_chu_thanh_toan"].fillna("")
        })
        shown_count = min(len(view_df), st.session_state.orders_show_limit)
        cd1, cd2, cd3 = st.columns([2.2, 1.0, 1.3])
        cd1.caption(f"Hiển thị **{shown_count}/{len(view_df)}** đơn hàng.")
        if cd2.button("🔄 Làm mới", key="btn_refresh_orders", use_container_width=True):
            refresh(); st.rerun()
        if "excel_ready_key" not in st.session_state:
            st.session_state.excel_ready_key = None
        cur_excel_key = f"{len(out_df)}_{filter_order_st}_{filter_pay_st}_{filter_time}_{filter_npp}_{filter_sale_o}_{search_order_q}"
        if st.session_state.excel_ready_key != cur_excel_key:
            if cd3.button("📊 Xuất Excel", key="btn_prep_excel", use_container_width=True):
                b_data, m_type, ext = export_df_to_excel({"Danh sách đơn hàng": out_df})
                st.session_state.excel_payload = (b_data, m_type, ext)
                st.session_state.excel_ready_key = cur_excel_key
                st.rerun()
        else:
            b_data, m_type, ext = st.session_state.excel_payload
            cd3.download_button("📥 Tải Excel", data=b_data, file_name=f"VIFEX_DonHang_{date.today().strftime('%Y%m%d')}.{ext}", mime=m_type, key="btn_dl_excel", use_container_width=True)

    if "bulk_selected_orders" not in st.session_state:
        st.session_state.bulk_selected_orders = set()
    if "bulk_update_msg" in st.session_state:
        st.success(st.session_state.bulk_update_msg)
        del st.session_state.bulk_update_msg

    paged_view_df = view_df.head(st.session_state.orders_show_limit) if not view_df.empty else view_df
    visible_ma_dons = [str(x).strip() for x in paged_view_df["Ma_don"].tolist()] if not paged_view_df.empty else []

    # Thanh chọn nhanh nhiều đơn
    if not paged_view_df.empty:
        bs1, bs2, bs3 = st.columns([1.3, 1.1, 2.0])
        if bs1.button(f"☑️ Chọn tất cả trang này ({len(visible_ma_dons)})", key="btn_bulk_sel_all", use_container_width=True):
            for md in visible_ma_dons:
                st.session_state.bulk_selected_orders.add(md)
                st.session_state[f"chk_bulk_{md}"] = True
            st.rerun()
        if st.session_state.bulk_selected_orders:
            if bs2.button(f"☐ Bỏ chọn ({len(st.session_state.bulk_selected_orders)})", key="btn_bulk_clear", use_container_width=True):
                for md in list(st.session_state.bulk_selected_orders):
                    st.session_state[f"chk_bulk_{md}"] = False
                st.session_state.bulk_selected_orders = set()
                st.rerun()

    # Thanh công cụ thay đổi trạng thái hàng loạt (chỉ hiện khi có >= 1 đơn được chọn)
    if st.session_state.bulk_selected_orders:
        sel_list = sorted(st.session_state.bulk_selected_orders)
        with st.container(border=True):
            st.markdown(
                f"<div style='font-size:13.5px;font-weight:700;color:#15503F;margin-bottom:6px;'>"
                f"⚡ Đang chọn <b>{len(sel_list)}</b> đơn hàng — Thay đổi trạng thái hàng loạt</div>",
                unsafe_allow_html=True
            )
            bc1, bc2, bc3 = st.columns([1.5, 1.5, 1.1])
            bulk_new_ost = bc1.selectbox("📦 Tiến độ giao hàng", ["— Giữ nguyên —"] + ORDER_STATUSES, key="bulk_sel_ost")
            bulk_new_pst = bc2.selectbox("💳 Thanh toán & VAT", ["— Giữ nguyên —"] + PAYMENT_STATUSES, key="bulk_sel_pst")
            with bc3:
                st.write("")
                if st.button(f"💾 Áp dụng ({len(sel_list)} đơn)", key="btn_bulk_apply", type="primary", use_container_width=True):
                    target_ost = None if bulk_new_ost == "— Giữ nguyên —" else bulk_new_ost
                    target_pst = None if bulk_new_pst == "— Giữ nguyên —" else bulk_new_pst
                    if not target_ost and not target_pst:
                        st.warning("Vui lòng chọn ít nhất 1 trạng thái cần thay đổi.")
                    else:
                        cnt_ok = bulk_update_order_statuses(sel_list, new_order_status=target_ost, new_payment_status=target_pst)
                        for md in sel_list:
                            st.session_state[f"chk_bulk_{md}"] = False
                        st.session_state.bulk_selected_orders = set()
                        changed_parts = []
                        if target_ost: changed_parts.append(f"Giao hàng → **{target_ost}**")
                        if target_pst: changed_parts.append(f"Thanh toán → **{target_pst}**")
                        st.session_state.bulk_update_msg = f"Đã cập nhật hàng loạt **{cnt_ok}** đơn hàng ({', '.join(changed_parts)})."
                        st.rerun()

    for _, r in paged_view_df.iterrows():
        ma_don_row = str(r["Ma_don"]).strip()
        kh_info = get_kh_dict_fast(safe_str(r.get("Ma_KH")))
        ten_npp_disp = safe_str(kh_info.get("Ten_NPP")) or safe_str(r.get("Ma_KH")) or "Chưa có tên NPP"
        is_exp = (st.session_state.selected_order == r["Ma_don"])
        with st.container(border=True):
            c_chk, cl, cm, cr = st.columns([0.22, 2.15, 1.35, 0.68], vertical_alignment="center")
            with c_chk:
                st.markdown("""
                <style>
                div[class*="st-key-chk_bulk_"] label span[data-testid="stCheckbox"] > div:first-child,
                div[class*="st-key-btn_bulk_sel_all"] label span[data-testid="stCheckbox"] > div:first-child {
                    background-color: #FFFFFF !important;
                    border: 1.5px solid #94A3B8 !important;
                    border-radius: 4px !important;
                }
                </style>
                """, unsafe_allow_html=True)
                checked = st.checkbox(
                    "Chọn",
                    value=(ma_don_row in st.session_state.bulk_selected_orders),
                    key=f"chk_bulk_{ma_don_row}",
                    label_visibility="collapsed"
                )
                if checked and ma_don_row not in st.session_state.bulk_selected_orders:
                    st.session_state.bulk_selected_orders.add(ma_don_row)
                    st.rerun()
                elif not checked and ma_don_row in st.session_state.bulk_selected_orders:
                    st.session_state.bulk_selected_orders.discard(ma_don_row)
                    st.rerun()
            ngay_ld_raw = r.get("Ngay_len_don")
            if ngay_ld_raw and not pd.isna(ngay_ld_raw):
                try:
                    ngay_ld_str = pd.to_datetime(ngay_ld_raw).strftime("%d/%m/%Y")
                except Exception:
                    ngay_ld_str = safe_str(ngay_ld_raw)
            else:
                ngay_ld_str = ""
            date_tag_html = f' <span class="badge" style="background:#F1F5F9;color:#334155;margin-left:6px;">📅 {ngay_ld_str}</span>' if ngay_ld_str else ""
            cl.markdown(
                f'<div class="order-code-compact">{r["Ma_don"]}{date_tag_html}</div>'
                f'<div class="order-cust-compact">NPP {ten_npp_disp}</div>',
                unsafe_allow_html=True
            )
            cm.markdown(
                f'<div style="text-align:right;">{order_status_badge_html(r.get("Trang_thai_Don"))} {payment_status_badge_html(r.get("Trang_thai_TT"))}</div>'
                f'<div class="order-value-compact" style="text-align:right;margin-top:2px;">{money(order_total(r["Ma_don"]))}</div>',
                unsafe_allow_html=True
            )
            if cr.button("Đóng" if is_exp else "Chi tiết", key=f"lview_{r['Ma_don']}", use_container_width=True):
                st.session_state.selected_order = None if is_exp else r["Ma_don"]; st.rerun()
        if is_exp: render_order_detail_inline(r["Ma_don"])

    if not view_df.empty and len(view_df) > st.session_state.orders_show_limit:
        cm1, cm2 = st.columns(2)
        if cm1.button(f"⬇️ Xem thêm (+20 đơn)", key="btn_more_orders", use_container_width=True):
            st.session_state.orders_show_limit += 20; st.rerun()
        if cm2.button(f"📋 Hiện tất cả ({len(view_df)} đơn)", key="btn_all_orders", use_container_width=True):
            st.session_state.orders_show_limit = len(view_df); st.rerun()

elif nav in ["Lên đơn", "➕ Lên đơn"]:
    banner("Lên đơn hàng")
    v = st.session_state.order_form_version

    if "just_created_order" in st.session_state:
        msg, money_val = st.session_state.just_created_order
        st.success(f"Đã tạo đơn **{msg}** — tổng giá trị: **{money(money_val)}**")
        del st.session_state.just_created_order

    # Quản lý danh sách chỉ số dòng sản phẩm để có thể xóa trực tiếp từng dòng bất kỳ
    rows_state_key = f"order_row_ids_{v}"
    next_id_key = f"order_next_row_id_{v}"
    if rows_state_key not in st.session_state:
        init_cnt = max(1, int(st.session_state.get("order_items_count", 1)))
        st.session_state[rows_state_key] = list(range(init_cnt))
        st.session_state[next_id_key] = init_cnt

    row_ids = list(st.session_state[rows_state_key])
    if not row_ids:
        row_ids = [st.session_state[next_id_key]]
        st.session_state[rows_state_key] = row_ids
        st.session_state[next_id_key] += 1

    # Thanh thông tin khách hàng gọn gàng trên 1 hàng ngang
    with st.container(border=True):
        r_info1, r_info2, r_info3, r_info4 = st.columns([1.85, 1.0, 1.05, 1.3], vertical_alignment="center")
        ten_npp = r_info1.selectbox("Khách hàng (NPP)", khach_hang_df["Ten_NPP"].dropna().tolist(), key=f"fnpp_{v}")
        ngay_len_don = r_info2.date_input("Ngày lên đơn", value=date.today(), key=f"fdate_{v}")
        hinh_thuc_tt = r_info3.selectbox("Hình thức thanh toán", ["Tiền mặt", "Chuyển khoản", "Công nợ", "Khác"], key=f"fhttt_{v}")

        kh_matches = khach_hang_df[khach_hang_df["Ten_NPP"] == ten_npp]
        kh_row = kh_matches.iloc[0] if not kh_matches.empty else {}
        ma_kh = safe_str(kh_row.get("Ma_KH"))
        sale_pt = safe_str(kh_row.get("Sale_phu_trach"))
        sale_disp_name = sale_pt
        if sale_pt and not nhan_vien_df.empty and "Ma_NV" in nhan_vien_df.columns and "Ten_NV" in nhan_vien_df.columns:
            nv_m = nhan_vien_df[nhan_vien_df["Ma_NV"].astype(str).str.strip() == sale_pt]
            if not nv_m.empty:
                ten_nv_only = safe_str(nv_m.iloc[0]["Ten_NV"])
                sale_disp_name = f"{ten_nv_only} ({sale_pt})" if ten_nv_only else sale_pt

        r_info4.markdown(
            f'<div class="sale-pill" style="margin-top:20px;background:#F8FAFC;border-color:#E2E8F0;color:#0F172A;">'
            f'<span style="color:#64748B;font-size:11.5px;">Sale:</span>'
            f'<b style="color:#15503F;font-size:12.5px;">{sale_disp_name or "Chưa gán"}</b></div>',
            unsafe_allow_html=True
        )

    col_tt_sp = next((c for c in san_pham_df.columns if "trang_thai" in str(c).lower() or "trạng thái" in str(c).lower()), None)
    if col_tt_sp:
        active_sp = san_pham_df[~san_pham_df[col_tt_sp].astype(str).str.strip().str.lower().str.contains("ngừng|ngung|dừng|dung|khoá|khóa", na=False)]
        if active_sp.empty:
            active_sp = san_pham_df
    else:
        active_sp = san_pham_df

    col_img_sp = next((c for c in san_pham_df.columns if any(k in str(c).lower() for k in ["hinh_anh", "hình ảnh", "anh", "ảnh", "image", "img"])), None)
    col_dm_sp = next((c for c in san_pham_df.columns if "nhom" in str(c).lower() or "danh_muc" in str(c).lower()), None)
    col_dvt_sp = next((c for c in san_pham_df.columns if "don_vi" in str(c).lower() or "đơn vị" in str(c).lower() or "dvt" in str(c).lower()), None)

    dm_options = sorted([str(x).strip() for x in active_sp[col_dm_sp].dropna().unique() if str(x).strip()]) if col_dm_sp else []

    # Bố cục 2 cột chính: Trái (Danh sách sản phẩm dạng hàng ngang gọn nhẹ) | Phải (Tóm tắt & Chốt đơn)
    col_sp_main, col_order_summary = st.columns([2.25, 1.05], gap="medium")

    line_items = []
    est_total = 0.0
    tot_sl_dat = 0.0
    tot_tang = 0.0
    tot_ck_applied = 0.0
    summary_rows_html = []

    with col_sp_main:
        with st.container(border=True):
            # Hàng công cụ lọc danh mục + tìm nhanh + nút thêm sản phẩm
            tb1, tb2, tb3, tb4 = st.columns([1.2, 1.25, 1.15, 0.9], vertical_alignment="center")
            tb1.markdown("<div style='font-size:13.5px;font-weight:800;color:#15503F;'>📦 DANH SÁCH SẢN PHẨM</div>", unsafe_allow_html=True)
            sel_order_dm = tb2.selectbox("Lọc theo Danh mục", ["Tất cả danh mục"] + dm_options, key=f"f_order_dm_{v}", label_visibility="collapsed")
            sp_search_q = tb3.text_input("Tìm sản phẩm", "", placeholder="🔍 Tìm mã / tên SP...", key=f"f_order_q_{v}", label_visibility="collapsed")
            if tb4.button("➕ Thêm SP", key="badd", use_container_width=True):
                nid = st.session_state[next_id_key]
                st.session_state[rows_state_key].append(nid)
                st.session_state[next_id_key] = nid + 1
                st.session_state.order_items_count = len(st.session_state[rows_state_key])
                st.rerun()

            filtered_sp_df = active_sp.copy()
            if col_dm_sp and sel_order_dm != "Tất cả danh mục":
                sub_dm = filtered_sp_df[filtered_sp_df[col_dm_sp].astype(str).str.strip() == sel_order_dm]
                if not sub_dm.empty:
                    filtered_sp_df = sub_dm
            if sp_search_q.strip():
                q_sp = sp_search_q.strip().lower()
                mask_sp = filtered_sp_df["Ten_SP"].astype(str).str.lower().str.contains(q_sp, na=False)
                if "Ma_SP" in filtered_sp_df.columns:
                    mask_sp = mask_sp | filtered_sp_df["Ma_SP"].astype(str).str.lower().str.contains(q_sp, na=False)
                sub_q = filtered_sp_df[mask_sp]
                if not sub_q.empty:
                    filtered_sp_df = sub_q

            all_active_ten_sp_list = active_sp["Ten_SP"].dropna().tolist()
            filtered_ten_sp_list = filtered_sp_df["Ten_SP"].dropna().tolist() or all_active_ten_sp_list

            # Thu thập trước các sản phẩm đã chọn ở những dòng có SL đặt > 0 hoặc dòng đã cố định khi đổi bộ lọc
            # Nguyên tắc: Sản phẩm nào đã được chọn (và có SL đặt > 0, hoặc không bị ghi đè khi đổi nhóm) thì giữ nguyên
            chosen_so_far = set()
            has_filter_active = (sel_order_dm != "Tất cả danh mục") or bool(sp_search_q.strip())

            for idx_pos, rid in enumerate(row_ids):
                with st.container(border=True):
                    sp_key = f"sp_{v}_{rid}"
                    sl_key = f"sl_{v}_{rid}"
                    prev_sp = st.session_state.get(sp_key)
                    prev_sl = float(st.session_state.get(sl_key, 0) or 0)

                    avail_filtered = [sp for sp in filtered_ten_sp_list if sp not in chosen_so_far]
                    avail_all = [sp for sp in all_active_ten_sp_list if sp not in chosen_so_far]

                    # Nếu dòng này đã chọn sản phẩm và đã có SL đặt > 0 (hoặc chưa đổi bộ lọc), giữ nguyên sản phẩm đó
                    # ngay cả khi đổi sang nhóm danh mục khác để thêm sản phẩm mới
                    if prev_sp and prev_sp in all_active_ten_sp_list and prev_sp not in chosen_so_far:
                        if prev_sp in avail_filtered:
                            row_sp_options = avail_filtered
                        elif has_filter_active and prev_sl > 0:
                            # Giữ nguyên sản phẩm đã có số lượng khi lọc sang nhóm mới
                            row_sp_options = [prev_sp] + avail_filtered
                        elif not has_filter_active and prev_sp in avail_all:
                            row_sp_options = [prev_sp] + avail_all
                        else:
                            row_sp_options = avail_filtered if avail_filtered else avail_all
                    else:
                        row_sp_options = avail_filtered if avail_filtered else (avail_all if avail_all else list(filtered_ten_sp_list))
                        if prev_sp and prev_sp in chosen_so_far:
                            st.session_state[sp_key] = row_sp_options[0] if row_sp_options else None
                        elif not prev_sp and row_sp_options:
                            st.session_state[sp_key] = row_sp_options[0]

                    # Hàng trên cùng của thẻ dòng SP: Chọn sản phẩm + Nút xóa trực tiếp dòng đó
                    r_top_sp, r_top_del = st.columns([5.2, 0.55], vertical_alignment="center")
                    ten_sp = r_top_sp.selectbox(
                        f"Sản phẩm #{idx_pos + 1}",
                        row_sp_options,
                        key=sp_key,
                        label_visibility="collapsed"
                    )
                    if ten_sp:
                        chosen_so_far.add(ten_sp)
                    if r_top_del.button("🗑️", key=f"del_row_{v}_{rid}", help="Xóa dòng sản phẩm này", disabled=(len(row_ids) <= 1), use_container_width=True):
                        st.session_state[rows_state_key] = [x for x in row_ids if x != rid]
                        st.session_state.order_items_count = len(st.session_state[rows_state_key])
                        st.rerun()

                    sp_row = san_pham_df[san_pham_df["Ten_SP"] == ten_sp]
                    sp_info = sp_row.iloc[0] if not sp_row.empty else {}
                    ma_sp_cur = safe_str(sp_info.get("Ma_SP"))
                    cur_price = lookup_gia(ma_sp_cur, ngay_len_don, lich_su_gia_df) if ma_sp_cur else 0.0
                    dvt_cur = safe_str(sp_info.get(col_dvt_sp)) if col_dvt_sp else "Thùng"

                    img_url = get_local_product_image_data_uri(ma_sp_cur)
                    if not img_url and col_img_sp:
                        raw_img = safe_str(sp_info.get(col_img_sp))
                        img_url = normalize_image_url(raw_img)
                    thumb_inner = f'<img src="{img_url}" onerror="this.outerHTML=String.fromCodePoint(128230);" />' if img_url else "📦"

                    # Đọc trước giá trị hiện tại để tính Giá sau CK & Thành tiền đồng bộ
                    sl_pre = float(st.session_state.get(sl_key, 0) or 0)
                    ck_on_pre = bool(st.session_state.get(f"ck_chk_{v}_{rid}", False))
                    ck_mode_pre = st.session_state.get(f"ck_mode_{v}_{rid}", "đ")
                    ck_val_pre = float(st.session_state.get(f"ck_val_{v}_{rid}", 0) or 0)

                    raw_line_pre = sl_pre * cur_price
                    if ck_on_pre:
                        if ck_mode_pre == "%":
                            ck_amt_pre = round(raw_line_pre * (max(0.0, min(100.0, ck_val_pre)) / 100.0), 0)
                        else:
                            ck_amt_pre = max(0.0, ck_val_pre)
                    else:
                        ck_amt_pre = 0.0

                    line_after_ck_pre = max(0.0, raw_line_pre - ck_amt_pre)
                    unit_after_ck_pre = (line_after_ck_pre / sl_pre) if sl_pre > 0 else cur_price

                    # Hàng ngang siêu gọn: [Ảnh + Mã/ĐVT/Giá gốc] | [SL đặt] | [Tặng] | [Chiết khấu] | [Giá sau CK & Thành tiền]
                    c_img, c_sl, c_tg, c_ck, c_res = st.columns([1.65, 0.9, 0.85, 1.15, 1.35], vertical_alignment="center")

                    c_img.markdown(
                        f'<div style="display:flex;align-items:center;gap:8px;padding-top:4px;">'
                        f'<div class="sp-thumb" style="width:42px;height:42px;min-width:42px;">{thumb_inner}</div>'
                        f'<div style="font-size:11.5px;line-height:1.4;color:#475569;">'
                        f'<b style="color:#0F172A;">{ma_sp_cur or "—"}</b> • {dvt_cur or "Thùng"}<br/>'
                        f'Giá gốc: <b style="color:#15503F;">{money(cur_price)}</b>'
                        f'</div></div>',
                        unsafe_allow_html=True
                    )

                    sl_dat = c_sl.number_input("SL đặt", min_value=0, value=0, key=sl_key)
                    tang = c_tg.number_input("Tặng", min_value=0.0, value=0.0, step=0.1, key=f"t_{v}_{rid}")

                    with c_ck:
                        use_ck = st.checkbox("Chiết khấu", value=False, key=f"ck_chk_{v}_{rid}")
                        chiet_khau_vnd = 0.0
                        if use_ck:
                            ck_c1, ck_c2 = st.columns([0.95, 1.35])
                            ck_mode = ck_c1.selectbox("Loại", ["đ", "%"], key=f"ck_mode_{v}_{rid}", label_visibility="collapsed")
                            raw_line_now = float(sl_dat) * cur_price
                            if ck_mode == "%":
                                pct_v = ck_c2.number_input("CK %", min_value=0.0, max_value=100.0, value=0.0, step=0.5, key=f"ck_val_{v}_{rid}", label_visibility="collapsed")
                                chiet_khau_vnd = round(raw_line_now * (float(pct_v) / 100.0), 0)
                            else:
                                vnd_v = ck_c2.number_input("CK đ", min_value=0.0, value=0.0, step=10000.0, key=f"ck_val_{v}_{rid}", label_visibility="collapsed")
                                chiet_khau_vnd = max(0.0, float(vnd_v))

                    final_line_money = max(0.0, (float(sl_dat) * cur_price) - chiet_khau_vnd)
                    unit_after_ck_now = (final_line_money / float(sl_dat)) if float(sl_dat) > 0 else cur_price

                    c_res.markdown(
                        f'<div style="background:#F8FAFC;border:1px solid #E2E8F0;border-radius:8px;padding:6px 10px;text-align:right;line-height:1.55;">'
                        f'<div style="font-size:11px;color:#64748B;">Giá sau CK: <b style="color:#0F172A;">{money(unit_after_ck_now)}</b></div>'
                        f'<div style="font-size:12.5px;font-weight:800;color:#15503F;margin-top:2px;">TT: {money(final_line_money)}</div>'
                        f'</div>',
                        unsafe_allow_html=True
                    )

                    est_total += final_line_money
                    tot_sl_dat += float(sl_dat)
                    tot_tang += float(tang)
                    tot_ck_applied += chiet_khau_vnd
                    line_items.append((ten_sp, sl_dat, tang, chiet_khau_vnd))

                    if float(sl_dat) > 0 or float(tang) > 0:
                        short_sp = ten_sp if len(ten_sp) <= 26 else (ten_sp[:24] + "…")
                        qty_tag = f"{int(sl_dat)} {dvt_cur or 'Thùng'}"
                        if float(tang) > 0:
                            tg_s = int(tang) if float(tang).is_integer() else round(float(tang), 1)
                            qty_tag += f" (+{tg_s} tặng)"
                        summary_rows_html.append(
                            f'<div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;font-size:12px;line-height:1.55;padding:5px 0;border-bottom:1px dashed #E2E8F0;">'
                            f'<span style="color:#334155;">• <b>{ma_sp_cur}</b> ({short_sp}) × {qty_tag}</span>'
                            f'<b style="color:#0F172A;white-space:nowrap;">{money(final_line_money)}</b>'
                            f'</div>'
                        )

            if st.button("➕ Thêm dòng sản phẩm mới", key="badd_bottom", use_container_width=True):
                nid = st.session_state[next_id_key]
                st.session_state[rows_state_key].append(nid)
                st.session_state[next_id_key] = nid + 1
                st.session_state.order_items_count = len(st.session_state[rows_state_key])
                st.rerun()

    # CỘT PHẢI: TÓM TẮT ĐƠN HÀNG & XÁC NHẬN TẠO ĐƠN
    with col_order_summary:
        with st.container(border=True):
            st.markdown("<div style='font-size:13.5px;font-weight:800;color:#15503F;border-bottom:1px solid #EAEEF4;padding-bottom:7px;margin-bottom:8px;'>🛒 TÓM TẮT ĐƠN HÀNG</div>", unsafe_allow_html=True)
            st.markdown(
                f'<div style="font-size:12px;color:#475569;line-height:1.65;margin-bottom:8px;">'
                f'Khách hàng: <b style="color:#0F172A;">{ten_npp}</b> ({ma_kh or "—"})<br/>'
                f'Ngày lên đơn: <b>{ngay_len_don.strftime("%d/%m/%Y")}</b> • TT: <b>{hinh_thuc_tt}</b>'
                f'</div>',
                unsafe_allow_html=True
            )

            if summary_rows_html:
                st.markdown("".join(summary_rows_html), unsafe_allow_html=True)
            else:
                st.markdown('<div style="font-size:12px;color:#94A3B8;font-style:italic;padding:8px 0;">Chưa nhập số lượng sản phẩm nào...</div>', unsafe_allow_html=True)

            sl_dat_fmt = int(tot_sl_dat) if float(tot_sl_dat).is_integer() else round(tot_sl_dat, 1)
            tang_fmt = int(tot_tang) if float(tot_tang).is_integer() else round(tot_tang, 1)
            st.markdown(
                f'<div style="margin-top:10px;padding-top:8px;border-top:1px solid #EAEEF4;font-size:12.5px;line-height:1.8;color:#334155;">'
                f'<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Tổng số lượng đặt:</span><b>{sl_dat_fmt} Thùng</b></div>'
                f'<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Tổng số lượng tặng:</span><b>{tang_fmt}</b></div>'
                f'<div style="display:flex;justify-content:space-between;padding:2px 0;"><span>Tổng chiết khấu:</span><b style="color:#D92B2B;">-{money(tot_ck_applied)}</b></div>'
                f'</div>',
                unsafe_allow_html=True
            )

            st.markdown(
                f'<div style="background:#15503F;color:#FFFFFF;border-radius:10px;padding:10px 14px;margin:10px 0 8px 0;line-height:1.45;">'
                f'<div style="font-size:11px;font-weight:600;opacity:0.9;letter-spacing:0.3px;">TỔNG TIỀN THANH TOÁN</div>'
                f'<div style="font-size:21px;font-weight:800;line-height:1.25;margin-top:3px;">{money(est_total)}</div>'
                f'</div>',
                unsafe_allow_html=True
            )

            with st.container(key="btn_submit_order"):
                submit_clicked = st.button("✅ XÁC NHẬN TẠO ĐƠN HÀNG", use_container_width=True, type="primary")

            ghi_chu_tt = st.text_area(
                "Ghi chú giao hàng / thanh toán",
                "",
                placeholder="Ghi chú giao hàng / thanh toán...",
                height=72,
                key=f"fnote_{v}",
                label_visibility="collapsed"
            )

    if submit_clicked:
        valid_items = [li for li in line_items if li[1] > 0]
        if not valid_items: st.error("Cần ít nhất 1 dòng có SL đặt > 0."); st.stop()
        dh_ws, ctdh_ws = get_ws("Don_hang"), get_ws("Chi_tiet_don_hang")
        ma_don = next_code(dh_ws, 1, "DH", 5)
        dh_ws.append_row([str(ma_don), str(ngay_len_don.strftime("%Y-%m-%d")), str(ma_kh), str(sale_pt), "Lên đơn", str(hinh_thuc_tt), str(ghi_chu_tt), str(ngay_len_don.strftime("%Y-%m-%d")), int(ngay_len_don.month), int(ngay_len_don.year), "Chưa thanh toán"], value_input_option="USER_ENTERED")
        tot = 0
        for sp_name, sl, tg, ck in valid_items:
            sp_m = safe_str(san_pham_df[san_pham_df["Ten_SP"] == sp_name].iloc[0]["Ma_SP"])
            pr = lookup_gia(sp_m, ngay_len_don, lich_su_gia_df)
            tt = float(sl * pr - ck)
            tot += tt
            ctdh_ws.append_row([next_code(ctdh_ws, 1, "CT", 5), str(ma_don), str(sp_m), int(sl), float(tg), float(pr), float(ck), float(tt), float(sl + tg), "Lên đơn", int(ngay_len_don.month), int(ngay_len_don.year)], value_input_option="USER_ENTERED")
        st.session_state.order_items_count = 1
        if rows_state_key in st.session_state:
            del st.session_state[rows_state_key]
        if next_id_key in st.session_state:
            del st.session_state[next_id_key]
        st.session_state.order_form_version += 1
        st.session_state.just_created_order = (ma_don, tot); refresh(); st.rerun()

elif nav in ["Báo giá", "📄 Báo giá"]:
    banner("Xuất bảng báo giá", subtitle="Tạo nhanh bảng báo giá chuẩn VIFEX, xem trước trực tiếp và xuất PDF / Excel")

    if "quote_row_ids" not in st.session_state:
        st.session_state.quote_row_ids = [0]
        st.session_state.quote_next_id = 1

    q_row_ids = list(st.session_state.quote_row_ids)
    if not q_row_ids:
        q_row_ids = [st.session_state.quote_next_id]
        st.session_state.quote_row_ids = q_row_ids
        st.session_state.quote_next_id += 1

    col_tt_sp = next((c for c in san_pham_df.columns if "trang_thai" in str(c).lower() or "trạng thái" in str(c).lower()), None)
    if col_tt_sp:
        active_sp_q = san_pham_df[~san_pham_df[col_tt_sp].astype(str).str.strip().str.lower().str.contains("ngừng|ngung|dừng|dung|khoá|khóa", na=False)]
        if active_sp_q.empty:
            active_sp_q = san_pham_df
    else:
        active_sp_q = san_pham_df

    col_dm_q = next((c for c in san_pham_df.columns if "nhom" in str(c).lower() or "danh_muc" in str(c).lower()), None)
    col_dvt_q = next((c for c in san_pham_df.columns if "don_vi" in str(c).lower() or "đơn vị" in str(c).lower() or "dvt" in str(c).lower()), None)
    col_qc_q = next((c for c in san_pham_df.columns if "quy_cach" in str(c).lower() or "quy cách" in str(c).lower()), None)
    dm_opts_q = sorted([str(x).strip() for x in active_sp_q[col_dm_q].dropna().unique() if str(x).strip()]) if col_dm_q else []

    col_q_left, col_q_right = st.columns([1.35, 1.15], gap="medium")

    quote_items_built = []
    with col_q_left:
        with st.container(border=True):
            st.markdown("<div style='font-size:13px;font-weight:800;color:#15503F;margin-bottom:4px;'>1. THÔNG TIN CHUNG & KHÁCH HÀNG</div>", unsafe_allow_html=True)
            qi1, qi2 = st.columns([1.4, 1.0])
            npp_opts_q = ["Báo giá chung (Không ghi tên NPP)"] + khach_hang_df["Ten_NPP"].dropna().tolist()
            sel_q_npp = qi1.selectbox("Khách hàng / Nhà phân phối", npp_opts_q, key="q_sel_npp")
            default_kv = ""
            if sel_q_npp != "Báo giá chung (Không ghi tên NPP)":
                km_q = khach_hang_df[khach_hang_df["Ten_NPP"] == sel_q_npp]
                if not km_q.empty and "Khu_vuc" in km_q.columns:
                    default_kv = safe_str(km_q.iloc[0].get("Khu_vuc"))
            q_area = qi2.text_input("Khu vực áp dụng", value=default_kv, placeholder="VD: Miền Bắc, Nam Định...", key=f"q_area_{sel_q_npp}")

            qi3, qi4, qi5 = st.columns([1.0, 1.1, 1.1], vertical_alignment="center")
            q_eff_date = qi3.date_input("Ngày hiệu lực", value=date.today(), key="q_eff_date")
            with qi4:
                st.write("")
                q_until_changed = st.checkbox("Đến khi có thay đổi", value=True, key="q_until_chg")
            q_orientation = qi5.selectbox("Khổ giấy xuất", ["A4 Dọc (Portrait)", "A4 Ngang (Landscape)"], key="q_orient")

            with st.expander("🏢 Tùy chỉnh đầu trang, thưởng doanh số & điều khoản cuối báo giá", expanded=True):
                q_comp_name = st.text_input("Tên công ty", value="CÔNG TY TNHH VIFEX", key="q_comp_name")
                q_comp_addr = st.text_input("Địa chỉ văn phòng", value="VPHN: IMPERIAL 5 VINHOME SMART CITY NAM TỪ LIÊM HÀ NỘI", key="q_comp_addr")
                q_comp_hotline = st.text_input("Hotline", value="HOTLINE: 0983940890/0902322922", key="q_comp_hotline")
                q_flow = st.text_input("Quy trình", value="NPP Lên đơn >>> Vifex Check kho >>> NPP Chuyển khoản >>> Vifex Giao hàng >>> Vifex Hỗ trợ NPP", key="q_flow")
                q_term1 = st.text_input("Điều khoản 1 (VAT & vận chuyển)", value="1  GIÁ ĐÃ BAO GỒM VAT VÀ CHI PHÍ VẬN CHUYỂN ĐẾN CHÀNH XE NPP CHỈ ĐỊNH", key="q_term1")
                q_term2 = st.text_area("Thưởng doanh số & chính sách áp dụng (tùy biến tự do)", value="2  THƯỞNG THÁNG 1% NPP ĐẠT 150TR, THƯỞNG QUÝ 1%", height=72, key="q_term2")
                qb1, qb2, qb3 = st.columns([1.6, 1.2, 1.0])
                q_bank1 = qb1.text_input("Số tài khoản", value="STK  VIETINBANK 116003017106 CN NAM THĂNG LONG", key="q_bank1")
                q_bank2 = qb2.text_input("Chủ tài khoản", value="CÔNG TY TNHH VIFEX", key="q_bank2")
                q_bank3 = qb3.text_input("Mã số doanh nghiệp", value="MSDN 0111122490", key="q_bank3")
                q_wishes = st.text_input("Lời chúc cuối trang", value="CHÚC QUÝ KHÁCH NPP KINH DOANH THÀNH CÔNG !", key="q_wishes")
                q_show_sig = st.checkbox("Hiển thị mục chữ ký 2 bên ở cuối báo giá", value=False, key="q_show_sig")

        with st.container(border=True):
            qt1, qt2, qt3, qt4 = st.columns([1.3, 1.25, 1.15, 0.85], vertical_alignment="center")
            qt1.markdown("<div style='font-size:13px;font-weight:800;color:#15503F;'>2. SẢN PHẨM BÁO GIÁ</div>", unsafe_allow_html=True)
            sel_q_dm = qt2.selectbox("Danh mục", ["Tất cả danh mục"] + dm_opts_q, key="q_filter_dm", label_visibility="collapsed")
            q_sp_search = qt3.text_input("Tìm SP", "", placeholder="🔍 Tìm mã / tên...", key="q_search_sp", label_visibility="collapsed")
            if qt4.button("➕ Thêm SP", key="q_btn_add_top", use_container_width=True):
                nid = st.session_state.quote_next_id
                st.session_state.quote_row_ids.append(nid)
                st.session_state.quote_next_id = nid + 1
                st.rerun()

            f_sp_q_df = active_sp_q.copy()
            if col_dm_q and sel_q_dm != "Tất cả danh mục":
                sub_dm_q = f_sp_q_df[f_sp_q_df[col_dm_q].astype(str).str.strip() == sel_q_dm]
                if not sub_dm_q.empty:
                    f_sp_q_df = sub_dm_q
            if q_sp_search.strip():
                kw_q = q_sp_search.strip().lower()
                m_q = f_sp_q_df["Ten_SP"].astype(str).str.lower().str.contains(kw_q, na=False)
                if "Ma_SP" in f_sp_q_df.columns:
                    m_q = m_q | f_sp_q_df["Ma_SP"].astype(str).str.lower().str.contains(kw_q, na=False)
                sub_kw = f_sp_q_df[m_q]
                if not sub_kw.empty:
                    f_sp_q_df = sub_kw

            all_q_sp_list = active_sp_q["Ten_SP"].dropna().tolist()
            filt_q_sp_list = f_sp_q_df["Ten_SP"].dropna().tolist() or all_q_sp_list

            chosen_q_set = set()
            has_q_filter = (sel_q_dm != "Tất cả danh mục") or bool(q_sp_search.strip())

            for idx_qr, qrid in enumerate(q_row_ids):
                with st.container(border=True):
                    q_sp_key = f"q_sp_{qrid}"
                    prev_q_sp = st.session_state.get(q_sp_key)
                    avail_q_filt = [s for s in filt_q_sp_list if s not in chosen_q_set]
                    avail_q_all = [s for s in all_q_sp_list if s not in chosen_q_set]

                    if prev_q_sp and prev_q_sp in all_q_sp_list and prev_q_sp not in chosen_q_set:
                        if prev_q_sp in avail_q_filt:
                            q_opts_row = avail_q_filt
                        elif has_q_filter:
                            q_opts_row = [prev_q_sp] + avail_q_filt
                        else:
                            q_opts_row = [prev_q_sp] + avail_q_all
                    else:
                        q_opts_row = avail_q_filt if avail_q_filt else (avail_q_all if avail_q_all else list(filt_q_sp_list))
                        if prev_q_sp and prev_q_sp in chosen_q_set:
                            st.session_state[q_sp_key] = q_opts_row[0] if q_opts_row else None
                        elif not prev_q_sp and q_opts_row:
                            st.session_state[q_sp_key] = q_opts_row[0]

                    qr_top1, qr_top2 = st.columns([5.2, 0.6], vertical_alignment="center")
                    ten_sp_q = qr_top1.selectbox(f"SP #{idx_qr + 1}", q_opts_row, key=q_sp_key, label_visibility="collapsed")
                    if ten_sp_q:
                        chosen_q_set.add(ten_sp_q)
                    if qr_top2.button("🗑️", key=f"q_del_{qrid}", disabled=(len(q_row_ids) <= 1), use_container_width=True):
                        st.session_state.quote_row_ids = [x for x in q_row_ids if x != qrid]
                        st.rerun()

                    sp_r_q = san_pham_df[san_pham_df["Ten_SP"] == ten_sp_q]
                    sp_i_q = sp_r_q.iloc[0] if not sp_r_q.empty else {}
                    ma_sp_q = safe_str(sp_i_q.get("Ma_SP"))
                    auto_price_q = lookup_gia(ma_sp_q, q_eff_date, lich_su_gia_df) if ma_sp_q else 0.0
                    dvt_q = safe_str(sp_i_q.get(col_dvt_q)) if col_dvt_q else "Thùng"
                    qc_q = safe_str(sp_i_q.get(col_qc_q)) if col_qc_q else dvt_q

                    img_uri_q = get_local_product_image_data_uri(ma_sp_q)
                    thumb_q = f'<img src="{img_uri_q}" onerror="this.outerHTML=String.fromCodePoint(128230);" />' if img_uri_q else "📦"

                    qc1, qc2, qc3, qc4, qc5 = st.columns([0.85, 1.15, 1.35, 1.0, 1.35], vertical_alignment="center")
                    qc1.markdown(
                        f'<div class="sp-thumb" style="width:44px;height:44px;min-width:44px;margin-top:14px;">{thumb_q}</div>',
                        unsafe_allow_html=True
                    )
                    unit_in = qc2.text_input("Đơn vị/Thùng", value=qc_q or dvt_q or "Thùng", key=f"q_unit_{qrid}_{ma_sp_q}")
                    price_in = qc3.number_input("Giá NPP (đ)", min_value=0, value=int(round(auto_price_q)), step=5000, key=f"q_price_{qrid}_{ma_sp_q}")
                    ck_in = qc4.text_input("Chiết khấu", value="", placeholder="VD: 5% / 20k", key=f"q_ck_{qrid}")
                    ctkm_in = qc5.text_input("CTKM / Ghi chú", value="", placeholder="VD: Mua 10 tặng 1", key=f"q_ctkm_{qrid}")

                    quote_items_built.append({
                        "ma_sp": ma_sp_q,
                        "ten_sp": ten_sp_q,
                        "quy_cach": unit_in,
                        "dvt": dvt_q,
                        "gia_npp": price_in,
                        "chiet_khau": ck_in,
                        "ctkm": ctkm_in,
                    })

            if st.button("➕ Thêm dòng sản phẩm báo giá", key="q_btn_add_bot", use_container_width=True):
                nid = st.session_state.quote_next_id
                st.session_state.quote_row_ids.append(nid)
                st.session_state.quote_next_id = nid + 1
                st.rerun()

    with col_q_right:
        cust_lbl = "" if sel_q_npp == "Báo giá chung (Không ghi tên NPP)" else sel_q_npp
        eff_str = q_eff_date.strftime("%d/%m/%Y")

        with st.container(border=True):
            preview_html = build_quotation_html(
                q_comp_name, q_comp_addr, q_comp_hotline, eff_str, q_until_changed,
                cust_lbl, q_area, quote_items_built, q_orientation,
                q_flow, q_term1, q_term2, q_bank1, q_bank2, q_bank3, q_wishes, q_show_sig
            )
            xlsx_bytes = generate_quotation_excel_bytes(
                q_comp_name, q_comp_addr, q_comp_hotline, eff_str, q_until_changed,
                cust_lbl, q_area, quote_items_built, q_orientation,
                q_flow, q_term1, q_term2, q_bank1, q_bank2, q_bank3, q_wishes, q_show_sig
            )

            ex1, ex2, ex3 = st.columns([1.25, 1.15, 0.95], vertical_alignment="center")
            ex1.markdown(f"<div style='font-size:13px;font-weight:800;color:#15503F;'>👁️ XEM TRƯỚC ({q_orientation.split()[0]})</div>", unsafe_allow_html=True)

            # Nút xuất PDF trực tiếp từ chính HTML Times New Roman (vector sắc nét, giống 100% bản xem trước)
            page_orient_css = "landscape" if "Ngang" in q_orientation else "portrait"
            print_doc_title = f"VIFEX_BaoGia_{q_eff_date.strftime('%Y%m%d')}"
            full_print_html = (
                f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{print_doc_title}</title>"
                f"<style>"
                f"@page {{ size: A4 {page_orient_css}; margin: 12mm; }}"
                f"body {{ margin: 0; padding: 0; background: #FFFFFF; font-family: 'Times New Roman', Times, serif; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }}"
                f"div[style*='border-radius:10px'] {{ border: none !important; padding: 0 !important; max-width: 100% !important; }}"
                f"table {{ page-break-inside: auto; }} tr {{ page-break-inside: avoid; page-break-after: auto; }}"
                f"</style></head><body>{preview_html}</body></html>"
            )
            b64_print_html = base64.b64encode(full_print_html.encode("utf-8")).decode("ascii")
            with ex2:
                st.components.v1.html(
                    f"""
                    <button id="btnPrintQuote" style="
                        width: 100%; height: 36px; background: #15503F; color: #FFFFFF;
                        border: 1px solid #15503F; border-radius: 8px; font-weight: 600;
                        font-size: 13px; cursor: pointer; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
                        display: flex; align-items: center; justify-content: center; gap: 6px;
                    ">📄 Xuất PDF</button>
                    <script>
                    document.getElementById('btnPrintQuote').addEventListener('click', function() {{
                        var raw = decodeURIComponent(escape(window.atob('{b64_print_html}')));
                        var w = window.open('', '_blank', 'width=960,height=1100');
                        if (!w) {{ alert('Vui lòng cho phép mở cửa sổ bật lên (pop-up) để xuất PDF.'); return; }}
                        w.document.open();
                        w.document.write(raw);
                        w.document.close();
                        w.focus();
                        setTimeout(function() {{ w.print(); }}, 350);
                    }});
                    </script>
                    """,
                    height=40
                )

            ex3.download_button(
                "📊 Xuất Excel",
                data=xlsx_bytes,
                file_name=f"VIFEX_BaoGia_{q_eff_date.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_quote_xlsx",
                use_container_width=True
            )

            st.markdown(preview_html, unsafe_allow_html=True)


elif nav in ["Lương Sale", "💰 Lương Sale"]:
    banner("Doanh số & Lương Sale")
    if nhan_vien_df.empty or merged.empty: st.info("Chưa có đủ dữ liệu để tính lương.")
    else:
        ten_nv = st.selectbox("Chọn nhân viên Sale", nhan_vien_df["Ten_NV"].tolist())
        cm, cy = st.columns(2)
        thang = cm.selectbox("Tháng", list(range(1, 13)), index=(date.today().month - 1), key="sth")
        nam = cy.number_input("Năm", min_value=2020, max_value=2100, value=date.today().year, step=1, key="syr")
        nv_row = nhan_vien_df[nhan_vien_df["Ten_NV"] == ten_nv].iloc[0]
        ma_nv, ty_le_hh = nv_row["Ma_NV"], float(nv_row.get("Ty_le_hoa_hong") or 0.02)

        v_df = merged[merged["Trang_thai_Don"].isin(["Gửi kho", "Đang giao", "Đã giao"])].copy()
        v_df["Ngay_len_don"] = pd.to_datetime(v_df["Ngay_len_don"], errors="coerce")
        of_sale = v_df[(v_df["Sale_phu_trach"] == ma_nv) & (v_df["Ngay_len_don"].dt.month == thang) & (v_df["Ngay_len_don"].dt.year == nam)]
        dt = of_sale["Thanh_tien"].sum()
        dt_vat = dt * 0.92
        luong_cb = dt_vat * ty_le_hh

        is_dat = any(kw in str(ten_nv).lower() for kw in ["đạt", "dat"])
        ttan = tduc = 0
        if is_dat:
            tan_r = nhan_vien_df[nhan_vien_df["Ten_NV"].str.lower().str.contains("tân|tan", na=False)]
            if not tan_r.empty:
                ttan = v_df[(v_df["Sale_phu_trach"] == tan_r.iloc[0]["Ma_NV"]) & (v_df["Ngay_len_don"].dt.month == thang) & (v_df["Ngay_len_don"].dt.year == nam)]["Thanh_tien"].sum() * 0.92 * 0.01
            duc_r = nhan_vien_df[nhan_vien_df["Ten_NV"].str.lower().str.contains("đức|duc", na=False)]
            if not duc_r.empty:
                tduc = v_df[(v_df["Sale_phu_trach"] == duc_r.iloc[0]["Ma_NV"]) & (v_df["Ngay_len_don"].dt.month == thang) & (v_df["Ngay_len_don"].dt.year == nam)]["Thanh_tien"].sum() * 0.92 * 0.01

        luong_tong = luong_cb + ttan + tduc
        c1, c2 = st.columns(2)
        c1.markdown(f'<div class="metric-box"><div class="metric-label">Doanh thu sau VAT 8%</div><div class="metric-value" style="color:{GREEN};">{money(dt_vat)}</div></div>', unsafe_allow_html=True)
        c2.markdown(f'<div class="metric-box"><div class="metric-label">Lương thực nhận</div><div class="metric-value" style="color:{RED};">{money(luong_tong)}</div></div>', unsafe_allow_html=True)

        if not of_sale.empty:
            df_nhom = of_sale.merge(khach_hang_df[["Ma_KH", "Ten_NPP"]], on="Ma_KH", how="left").merge(san_pham_df[["Ma_SP", "Nhom_danh_muc"]], on="Ma_SP", how="left")
            by_npp = df_nhom.groupby(["Ten_NPP", "Nhom_danh_muc"]).agg(San_luong=("San_luong_xuat_kho", "sum"), Doanh_thu=("Thanh_tien", "sum")).reset_index()
            by_npp_disp = by_npp.copy(); by_npp_disp["Doanh_thu"] = by_npp_disp["Doanh_thu"].apply(money)
            st.dataframe(by_npp_disp, hide_index=True, use_container_width=True)

elif nav in ["Dashboard", "📊 Dashboard"]:
    banner("Tổng quan", highlight_text="Báo cáo & Đối soát kinh doanh")
    if merged.empty:
        st.info("Chưa có dữ liệu đơn hàng để phân tích.")
    else:
        # 1. XÁC ĐỊNH ĐƠN HÀNG HỢP LỆ THEO TIÊU CHUẨN THỰC THU & CÔNG NỢ
        # Ghi nhận doanh thu / công nợ cho các đơn:
        # - Đã gửi kho ("Gửi kho"), Đang giao ("Đang giao"), Đã giao ("Đã giao")
        # - HOẶC đơn đã thanh toán (bắt đầu bằng "TT -")
        def is_revenue_eligible(r):
            o_st = safe_str(r.get("Trang_thai_Don"))
            p_st = safe_str(r.get("Trang_thai_TT"))
            is_in_operation = o_st in ["Gửi kho", "Đang giao", "Đã giao"]
            is_paid = p_st.startswith("TT -") or ("đã vat" in p_st.lower() and "chưa" not in p_st.lower())
            return is_in_operation or is_paid

        def is_order_paid(p_st):
            s = safe_str(p_st)
            return s.startswith("TT -") or ("đã vat" in s.lower() and "chưa" not in s.lower())

        valid_orders = merged[merged.apply(is_revenue_eligible, axis=1)].copy()
        valid_orders["Ngay_len_don_dt"] = pd.to_datetime(valid_orders["Ngay_len_don"], errors="coerce")

        # Danh sách Năm & Khu vực doanh số
        dash_year_opts, dash_kv_opts = get_year_and_region_options(valid_orders["Ngay_len_don_dt"], khach_hang_df)

        # Danh sách Nhóm danh mục
        col_dm = next((c for c in san_pham_df.columns if "nhom" in str(c).lower() or "danh_muc" in str(c).lower()), "Nhom_danh_muc")
        list_dm = sorted([str(x).strip() for x in san_pham_df[col_dm].dropna().unique() if str(x).strip()]) if col_dm in san_pham_df.columns else []

        # Danh sách Sale
        list_sales = ["Tất cả Sale"]
        if "Ten_NV" in nhan_vien_df.columns:
            list_sales += sorted([str(x).strip() for x in nhan_vien_df["Ten_NV"].dropna().unique() if str(x).strip()])

        # Danh sách NPP
        list_npp = ["Tất cả NPP"]
        if "Ten_NPP" in khach_hang_df.columns:
            list_npp += sorted([str(x).strip() for x in khach_hang_df["Ten_NPP"].dropna().unique() if str(x).strip()])

        # Bố trí bộ lọc chuẩn SaaS 2 hàng:
        # Hàng 1: Chọn Năm | Xem chu kỳ theo | Chọn Tháng/Quý | Khu vực doanh số
        # Hàng 2: Nhóm danh mục | Nhân viên Sale | Nhà phân phối | Dòng tiền
        # Hàng 3 (tùy chọn mở rộng gọn): Tiến độ giao hàng | Trạng thái TT & VAT
        with st.container(border=True):
            d_r1c1, d_r1c2, d_r1c3, d_r1c4 = st.columns(4)
            sel_dash_year = d_r1c1.selectbox("Chọn Năm", dash_year_opts, index=0, key="dash_f_year")
            sel_dash_mode = d_r1c2.selectbox("Xem chu kỳ theo", ["Theo Tháng", "Theo Quý"], index=0, key="dash_f_mode")
            if sel_dash_mode == "Theo Tháng":
                sub_opts_dash = ["Tất cả (mặc định)"] + [f"Tháng {m}" for m in range(1, 13)]
                sel_dash_sub = d_r1c3.selectbox("Chọn Tháng", sub_opts_dash, index=0, key="dash_f_month")
            else:
                sub_opts_dash = ["Tất cả (mặc định)"] + [f"Quý {q}" for q in range(1, 5)]
                sel_dash_sub = d_r1c3.selectbox("Chọn Quý", sub_opts_dash, index=0, key="dash_f_quarter")
            sel_dash_kv = d_r1c4.selectbox("Khu vực doanh số", dash_kv_opts, index=0, key="dash_f_kv")

            f_c2, f_c3, f_c4, f_c5 = st.columns(4)
            sel_dm = f_c2.multiselect("Nhóm danh mục", list_dm, default=[], placeholder="Tất cả nhóm hàng", key="dash_dm")
            sel_sale = f_c3.selectbox("Nhân viên Sale", list_sales, key="dash_sale")
            sel_npp = f_c4.selectbox("Nhà phân phối", list_npp, key="dash_npp")
            sel_pay = f_c5.selectbox("Dòng tiền", ["Tất cả dòng tiền", "Thực nhận (Đã TT)", "Chờ nhận (Công nợ)"], key="dash_pay")

            f_c6, f_c7 = st.columns(2)
            sel_dash_ost = f_c6.multiselect("Tiến độ giao hàng", ["Gửi kho", "Đang giao", "Đã giao"], default=[], placeholder="Tất cả tiến độ", key="dash_ost")
            sel_dash_pst = f_c7.multiselect("Trạng thái TT & VAT", PAYMENT_STATUSES, default=[], placeholder="Tất cả trạng thái TT", key="dash_pst")

        sel_time = f"{sel_dash_year}_{sel_dash_mode}_{sel_dash_sub}_{sel_dash_kv}"

        # 2. XỬ LÝ LỌC DỮ LIỆU
        filtered_df = apply_structured_period_and_region(
            valid_orders, valid_orders["Ngay_len_don_dt"], khach_hang_df,
            sel_dash_year, sel_dash_mode, sel_dash_sub, sel_dash_kv
        )
        if sel_dash_ost and not filtered_df.empty:
            filtered_df = filtered_df[filtered_df["Trang_thai_Don"].isin(sel_dash_ost)]
        if sel_dash_pst and not filtered_df.empty:
            filtered_df = filtered_df[filtered_df["Trang_thai_TT"].isin(sel_dash_pst)]

        # Ghép thông tin sản phẩm và nhóm danh mục
        if not filtered_df.empty:
            cols_sp = [c for c in ["Ma_SP", "Ten_SP", col_dm, "Don_vi_tinh"] if c in san_pham_df.columns]
            filtered_df = filtered_df.merge(san_pham_df[cols_sp], on="Ma_SP", how="left")
            filtered_df[col_dm] = filtered_df[col_dm].fillna("Khác")
            if "Don_vi_tinh" not in filtered_df.columns:
                filtered_df["Don_vi_tinh"] = "Thùng"
            filtered_df["Don_vi_tinh"] = filtered_df["Don_vi_tinh"].fillna("Thùng")

        # Lọc theo nhóm danh mục
        if sel_dm and not filtered_df.empty:
            filtered_df = filtered_df[filtered_df[col_dm].isin(sel_dm)]

        # Lọc theo Sale
        if sel_sale != "Tất cả Sale" and not filtered_df.empty:
            sale_match = nhan_vien_df[nhan_vien_df["Ten_NV"] == sel_sale]
            if not sale_match.empty:
                ma_nv_val = str(sale_match.iloc[0]["Ma_NV"]).strip()
                filtered_df = filtered_df[filtered_df["Sale_phu_trach"].astype(str).str.strip() == ma_nv_val]

        # Lọc theo NPP
        if sel_npp != "Tất cả NPP" and not filtered_df.empty:
            kh_match = khach_hang_df[khach_hang_df["Ten_NPP"] == sel_npp]
            if not kh_match.empty:
                ma_kh_val = str(kh_match.iloc[0]["Ma_KH"]).strip()
                filtered_df = filtered_df[filtered_df["Ma_KH"].astype(str).str.strip() == ma_kh_val]

        # Lọc theo dòng tiền
        if sel_pay == "Thực nhận (Đã TT)" and not filtered_df.empty:
            filtered_df = filtered_df[filtered_df["Trang_thai_TT"].apply(is_order_paid)]
        elif sel_pay == "Chờ nhận (Công nợ)" and not filtered_df.empty:
            filtered_df = filtered_df[~filtered_df["Trang_thai_TT"].apply(is_order_paid)]

        st.write("")

        def fmt_qty(num):
            s = f"{float(num):,.1f}"
            if s.endswith(".0"):
                s = s[:-2]
            return s.replace(",", ".")

        # 3. TÍNH TOÁN BÓC TÁCH DÒNG TIỀN VÀ LƯỢNG HÀNG
        dt_tong_hop_le = filtered_df["Thanh_tien"].sum() if not filtered_df.empty else 0.0
        
        paid_mask = filtered_df["Trang_thai_TT"].apply(is_order_paid) if not filtered_df.empty else pd.Series(dtype=bool)
        paid_df = filtered_df[paid_mask] if not filtered_df.empty else pd.DataFrame()
        unpaid_df = filtered_df[~paid_mask] if not filtered_df.empty else pd.DataFrame()

        dt_thuc_nhan = paid_df["Thanh_tien"].sum() if not paid_df.empty else 0.0
        sl_thuc_nhan = (paid_df["SL_dat"].sum() + paid_df["Tang"].sum()) if not paid_df.empty else 0.0
        don_thuc_nhan = paid_df["Ma_don"].nunique() if not paid_df.empty else 0

        dt_cho_nhan = unpaid_df["Thanh_tien"].sum() if not unpaid_df.empty else 0.0
        sl_cho_nhan = (unpaid_df["SL_dat"].sum() + unpaid_df["Tang"].sum()) if not unpaid_df.empty else 0.0
        don_cho_nhan = unpaid_df["Ma_don"].nunique() if not unpaid_df.empty else 0
        
        dt_thuan_vat8 = dt_tong_hop_le * 0.92
        tong_sl_dat = filtered_df["SL_dat"].sum() if not filtered_df.empty else 0.0
        tong_sl_tang = filtered_df["Tang"].sum() if not filtered_df.empty else 0.0
        tong_sl_xuat = tong_sl_dat + tong_sl_tang
        so_don_hop_le = filtered_df["Ma_don"].nunique() if not filtered_df.empty else 0
        aov = (dt_tong_hop_le / so_don_hop_le) if so_don_hop_le > 0 else 0.0

        # HÀNG 4 THẺ CHỈ SỐ KPI CHÍNH
        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f"""
            <div class="card-wrapper" style="background:#FFFFFF;border:1px solid #E6EBF0;border-top:4px solid #15503F;padding:12px 14px;border-radius:14px;">
                <div style="font-size:12px;font-weight:600;color:#15503F;">DOANH THU GHI NHẬN</div>
                <div style="font-size:19px;font-weight:800;color:#15503F;margin-top:2px;">{money(dt_tong_hop_le)}</div>
                <div style="font-size:11px;color:#4B5563;margin-top:2px;">Doanh thu thuần (-8% VAT): <b>{money(dt_thuan_vat8)}</b> ({so_don_hop_le} đơn)</div>
            </div>""", unsafe_allow_html=True)
        with k2:
            st.markdown(f"""
            <div class="card-wrapper" style="background:#FFFFFF;border:1px solid #E6EBF0;border-top:4px solid #0D9488;padding:12px 14px;border-radius:14px;">
                <div style="font-size:12px;font-weight:600;color:#0D9488;">THỰC NHẬN (ĐÃ TT)</div>
                <div style="font-size:19px;font-weight:800;color:#0D9488;margin-top:2px;">{money(dt_thuc_nhan)}</div>
                <div style="font-size:11px;color:#0D9488;margin-top:2px;">Lượng hàng: <b>{fmt_qty(sl_thuc_nhan)} thùng</b> ({don_thuc_nhan} đơn)</div>
            </div>""", unsafe_allow_html=True)
        with k3:
            st.markdown(f"""
            <div class="card-wrapper" style="background:#FFFFFF;border:1px solid #E6EBF0;border-top:4px solid #D92B2B;padding:12px 14px;border-radius:14px;">
                <div style="font-size:12px;font-weight:600;color:#D92B2B;">CHỜ NHẬN (CÔNG NỢ)</div>
                <div style="font-size:19px;font-weight:800;color:#D92B2B;margin-top:2px;">{money(dt_cho_nhan)}</div>
                <div style="font-size:11px;color:#D92B2B;margin-top:2px;">Hàng nợ: <b>{fmt_qty(sl_cho_nhan)} thùng</b> ({don_cho_nhan} đơn)</div>
            </div>""", unsafe_allow_html=True)
        with k4:
            st.markdown(f"""
            <div class="card-wrapper" style="background:#FFFFFF;border:1px solid #E6EBF0;border-top:4px solid #D97706;padding:12px 14px;border-radius:14px;">
                <div style="font-size:12px;font-weight:600;color:#D97706;">TỔNG HÀNG HÓA</div>
                <div style="font-size:19px;font-weight:800;color:#D97706;margin-top:2px;">{fmt_qty(tong_sl_xuat)} thùng</div>
                <div style="font-size:11px;color:#4B5563;margin-top:2px;">Đặt: <b>{fmt_qty(tong_sl_dat)}</b> | Tặng: <b>{fmt_qty(tong_sl_tang)}</b></div>
            </div>""", unsafe_allow_html=True)

        st.caption(f"📌 *Đang tổng hợp các đơn có tiến độ Gửi kho, Đang giao, Đã giao hoặc Đã TT. Giá trị đơn TB: **{money(aov)}**/đơn.*")
        st.write("")

        # BẢNG THEO DÕI ĐƠN HÀNG CHỜ GIAO & CHỜ THANH TOÁN (THEO ĐÚNG TIÊU CHÍ VẬN HÀNH)
        # Điều kiện liệt kê:
        # 1. Đơn đang ở kho chờ xuất giao: Tiến độ là "Gửi kho" (bất kể đã thanh toán hay chưa)
        # 2. Đơn chưa thanh toán: Bất kể tiến độ là Gửi kho, Đang giao hay Đã giao
        # (Lưu ý: Đơn "Đang giao" hoặc "Đã giao" mà ĐÃ THANH TOÁN thì đã xuất kho và thu tiền xong nên KHÔNG liệt kê)
        pending_mask = (filtered_df["Trang_thai_Don"] == "Gửi kho") | (~filtered_df["Trang_thai_TT"].apply(is_order_paid))
        pending_df = filtered_df[pending_mask] if not filtered_df.empty else pd.DataFrame()

        if not pending_df.empty:
            pending_merged = pending_df.copy()
            pending_merged = pending_merged.merge(khach_hang_df[["Ma_KH", "Ten_NPP"]], on="Ma_KH", how="left")
            pending_merged["Ten_NPP"] = pending_merged["Ten_NPP"].fillna(pending_merged["Ma_KH"]).fillna("Chưa rõ NPP")
            
            pending_orders = pending_merged.groupby(["Ma_don", "Ngay_len_don", "Ten_NPP", "Trang_thai_Don", "Trang_thai_TT"]).agg(
                SL_dat=("SL_dat", "sum"),
                Tang=("Tang", "sum"),
                Thanh_tien=("Thanh_tien", "sum")
            ).reset_index()
            pending_orders["Tong_thung"] = pending_orders["SL_dat"] + pending_orders["Tang"]
            pending_orders = pending_orders.sort_values("Ma_don", ascending=False)

            def classify_pending(r):
                is_paid = is_order_paid(r["Trang_thai_TT"])
                is_in_warehouse = (r["Trang_thai_Don"] == "Gửi kho")
                if is_in_warehouse and is_paid:
                    return "Chờ xuất kho (Đã TT)"
                elif is_in_warehouse and not is_paid:
                    return "Chờ xuất kho & Chờ TT"
                elif r["Trang_thai_Don"] == "Đang giao" and not is_paid:
                    return "Đang giao (Chờ TT)"
                elif r["Trang_thai_Don"] == "Đã giao" and not is_paid:
                    return "Đã giao (Chờ TT)"
                return "Chờ xử lý"

            pending_orders["Phan_loai"] = pending_orders.apply(classify_pending, axis=1)

            don_pending_cnt = pending_orders["Ma_don"].nunique()
            sl_pending_cnt = pending_orders["Tong_thung"].sum()
            dt_pending_cnt = pending_orders["Thanh_tien"].sum()

            with st.expander(f"⚠️ **DANH SÁCH ĐƠN CHỜ GIAO & CHỜ THANH TOÁN ({don_pending_cnt} đơn - {fmt_qty(sl_pending_cnt)} thùng - {money(dt_pending_cnt)})**", expanded=True):
                pending_disp = pd.DataFrame({
                    "Mã đơn": pending_orders["Ma_don"],
                    "Ngày lên đơn": pending_orders["Ngay_len_don"].astype(str),
                    "Nhà phân phối": pending_orders["Ten_NPP"],
                    "Tiến độ giao hàng": pending_orders["Trang_thai_Don"],
                    "Trạng thái TT": pending_orders["Trang_thai_TT"],
                    "Phân loại tồn đọng": pending_orders["Phan_loai"],
                    "SL thùng": pending_orders["Tong_thung"].apply(fmt_qty),
                    "Giá trị đơn (VNĐ)": pending_orders["Thanh_tien"].apply(money)
                })
                st.dataframe(pending_disp, hide_index=True, use_container_width=True)

        # 4. BẢNG CHI TIẾT: ĐỐI CHIẾU SẢN LƯỢNG SẢN PHẨM (NHÀ CUNG CẤP & KHO)
        st.markdown("<div style='font-size:14px;font-weight:700;color:#15503F;margin:10px 0 6px 0;'>📦 TỔNG HỢP LƯỢNG HÀNG XUẤT KHO</div>", unsafe_allow_html=True)
        
        if not filtered_df.empty:
            ncc_summary = filtered_df.groupby(["Ma_SP", "Ten_SP", col_dm, "Don_vi_tinh"]).agg(
                SL_dat=("SL_dat", "sum"),
                SL_tang=("Tang", "sum"),
                Doanh_thu=("Thanh_tien", "sum")
            ).reset_index()
            ncc_summary["Tong_xuat_kho"] = ncc_summary["SL_dat"] + ncc_summary["SL_tang"]
            ncc_summary = ncc_summary.sort_values("Tong_xuat_kho", ascending=False)

            # DataFrame hiển thị lên UI
            ncc_disp = pd.DataFrame({
                "Mã SP": ncc_summary["Ma_SP"],
                "Tên sản phẩm": ncc_summary["Ten_SP"],
                "Nhóm danh mục": ncc_summary[col_dm],
                "ĐVT": ncc_summary["Don_vi_tinh"],
                "SL đặt": ncc_summary["SL_dat"].apply(fmt_qty),
                "SL tặng": ncc_summary["SL_tang"].apply(fmt_qty),
                "Tổng xuất kho": ncc_summary["Tong_xuat_kho"].apply(fmt_qty),
                "Doanh thu sau CK": ncc_summary["Doanh_thu"].apply(money)
            })
            st.dataframe(ncc_disp, hide_index=True, use_container_width=True)

            # Nút tải Excel chuyên nghiệp cho bảng đối chiếu NCC
            exp_ncc_df = pd.DataFrame({
                "Mã SP": ncc_summary["Ma_SP"],
                "Tên sản phẩm": ncc_summary["Ten_SP"],
                "Nhóm danh mục": ncc_summary[col_dm],
                "Đơn vị tính": ncc_summary["Don_vi_tinh"],
                "Số lượng đặt": ncc_summary["SL_dat"],
                "Số lượng tặng": ncc_summary["SL_tang"],
                "Tổng sản lượng xuất kho": ncc_summary["Tong_xuat_kho"],
                "Doanh thu sau CK (VNĐ)": ncc_summary["Doanh_thu"]
            })
            ncc_excel_key = f"ncc_{sel_time}_{sel_dm}_{sel_sale}_{sel_npp}_{sel_pay}_{sel_dash_ost}_{sel_dash_pst}_{len(exp_ncc_df)}"
            if st.session_state.get("ncc_excel_key") != ncc_excel_key:
                if st.button("📊 Tạo file Excel đối chiếu NCC & Kho", key="btn_prep_ncc_excel", use_container_width=True):
                    b_ncc, m_ncc, ext_ncc = export_df_to_excel({"Doi_chieu_san_luong_NCC": exp_ncc_df})
                    st.session_state.ncc_excel_payload = (b_ncc, m_ncc, ext_ncc)
                    st.session_state.ncc_excel_key = ncc_excel_key
                    st.rerun()
            else:
                b_ncc, m_ncc, ext_ncc = st.session_state.ncc_excel_payload
                st.download_button("📥 Tải bảng đối chiếu NCC & Kho (Excel)", data=b_ncc, file_name=f"VIFEX_DoiChieu_NCC_{date.today().strftime('%Y%m%d')}.{ext_ncc}", mime=m_ncc, key="btn_dl_ncc_excel", use_container_width=True)
        else:
            st.info("Không có dữ liệu sản phẩm trong tiêu chí lọc đã chọn.")

        st.write("")

        # 5. PHÂN TÍCH CHUYÊN SÂU 2 CỘT (CƠ CẤU NHÓM HÀNG & TOP KHÁCH HÀNG NPP)
        col_an1, col_an2 = st.columns(2)
        with col_an1:
            st.markdown("<div style='font-size:13.5px;font-weight:700;color:#15503F;margin-bottom:6px;'>📊 CƠ CẤU & SẢN LƯỢNG THEO NHÓM HÀNG</div>", unsafe_allow_html=True)
            if not filtered_df.empty:
                by_cat = filtered_df.groupby(col_dm).agg(
                    SL_dat=("SL_dat", "sum"),
                    SL_tang=("Tang", "sum"),
                    Doanh_thu=("Thanh_tien", "sum")
                ).reset_index()
                by_cat["San_luong"] = by_cat["SL_dat"] + by_cat["SL_tang"]
                by_cat = by_cat.sort_values("Doanh_thu", ascending=False)
                tot_cat_dt = by_cat["Doanh_thu"].sum()
                by_cat["Ty_trong"] = by_cat["Doanh_thu"].apply(lambda v: f"{(v / tot_cat_dt * 100):.1f}%" if tot_cat_dt > 0 else "0%")
                
                cat_disp = pd.DataFrame({
                    "Nhóm hàng": by_cat[col_dm],
                    "Sản lượng (thùng)": by_cat["San_luong"].apply(fmt_qty),
                    "Doanh thu": by_cat["Doanh_thu"].apply(money),
                    "Tỷ trọng": by_cat["Ty_trong"]
                })
                st.dataframe(cat_disp, hide_index=True, use_container_width=True)
            else:
                st.info("Chưa có số liệu nhóm hàng.")

        with col_an2:
            st.markdown("<div style='font-size:13.5px;font-weight:700;color:#15503F;margin-bottom:6px;'>🏆 TOP 10 NHÀ PHÂN PHỐI NĂNG SUẤT</div>", unsafe_allow_html=True)
            if not filtered_df.empty:
                filtered_with_npp = filtered_df.merge(khach_hang_df[["Ma_KH", "Ten_NPP"]], on="Ma_KH", how="left")
                filtered_with_npp["Ten_NPP"] = filtered_with_npp["Ten_NPP"].fillna(filtered_with_npp["Ma_KH"]).fillna("Chưa rõ NPP")
                by_npp_dash = filtered_with_npp.groupby("Ten_NPP").agg(
                    So_don=("Ma_don", "nunique"),
                    SL_dat=("SL_dat", "sum"),
                    SL_tang=("Tang", "sum"),
                    Doanh_thu=("Thanh_tien", "sum")
                ).reset_index()
                by_npp_dash["San_luong"] = by_npp_dash["SL_dat"] + by_npp_dash["SL_tang"]
                by_npp_dash = by_npp_dash.sort_values("Doanh_thu", ascending=False).head(10)

                npp_disp = pd.DataFrame({
                    "Nhà phân phối": by_npp_dash["Ten_NPP"],
                    "Số đơn": by_npp_dash["So_don"],
                    "Sản lượng (thùng)": by_npp_dash["San_luong"].apply(fmt_qty),
                    "Doanh số": by_npp_dash["Doanh_thu"].apply(money)
                })
                st.dataframe(npp_disp, hide_index=True, use_container_width=True)
            else:
                st.info("Chưa có số liệu khách hàng.")

        st.write("")

        # 6. HIỆU SUẤT ĐỘI NGŨ SALE
        st.markdown("<div style='font-size:13.5px;font-weight:700;color:#15503F;margin:10px 0 6px 0;'>👥 HIỆU SUẤT BÁN HÀNG</div>", unsafe_allow_html=True)
        if not filtered_df.empty:
            sale_merged = filtered_df.copy()
            if "Ma_NV" in nhan_vien_df.columns and "Ten_NV" in nhan_vien_df.columns:
                sale_merged = sale_merged.merge(nhan_vien_df[["Ma_NV", "Ten_NV"]], left_on="Sale_phu_trach", right_on="Ma_NV", how="left")
                sale_merged["Ten_NV"] = sale_merged["Ten_NV"].fillna(sale_merged["Sale_phu_trach"]).fillna("Chưa rõ Sale")
            else:
                sale_merged["Ten_NV"] = sale_merged["Sale_phu_trach"].fillna("Chưa rõ Sale")

            by_sale_dash = sale_merged.groupby("Ten_NV").agg(
                So_don=("Ma_don", "nunique"),
                SL_dat=("SL_dat", "sum"),
                SL_tang=("Tang", "sum"),
                Doanh_thu=("Thanh_tien", "sum")
            ).reset_index()
            by_sale_dash["San_luong"] = by_sale_dash["SL_dat"] + by_sale_dash["SL_tang"]
            by_sale_dash = by_sale_dash.sort_values("Doanh_thu", ascending=False)
            by_sale_dash["Doanh_thu_vat8"] = by_sale_dash["Doanh_thu"] * 0.92

            sale_disp = pd.DataFrame({
                "Nhân viên Sale": by_sale_dash["Ten_NV"],
                "Số đơn": by_sale_dash["So_don"],
                "Sản lượng (thùng)": by_sale_dash["San_luong"].apply(fmt_qty),
                "Doanh thu hợp lệ": by_sale_dash["Doanh_thu"].apply(money),
                "Doanh thu thuần (-8% VAT)": by_sale_dash["Doanh_thu_vat8"].apply(money)
            })
            st.dataframe(sale_disp, hide_index=True, use_container_width=True)
        else:
            st.info("Chưa có số liệu nhân viên Sale.")

elif nav in ["Khách hàng", "👥 Khách hàng"]:
    banner("Danh sách khách hàng")
    cols = [c for c in ["Ma_KH", "Ten_NPP", "Sale_phu_trach", "Khu_vuc", "Trang_thai"] if c in khach_hang_df.columns]
    show = khach_hang_df[cols].dropna(subset=["Ten_NPP"]).copy() if "Ten_NPP" in khach_hang_df.columns else khach_hang_df.copy()

    # Map mã Sale sang tên Sale để lọc dễ nhìn
    nv_name_map = {}
    if not nhan_vien_df.empty and "Ma_NV" in nhan_vien_df.columns and "Ten_NV" in nhan_vien_df.columns:
        nv_name_map = {str(r["Ma_NV"]).strip(): safe_str(r["Ten_NV"]) for _, r in nhan_vien_df.iterrows()}

    with st.container(border=True):
        kc1, kc2, kc3, kc4 = st.columns(4)
        kh_q = kc1.text_input("Tìm kiếm khách hàng", "", placeholder="Nhập mã KH, tên NPP...", key="f_kh_q")

        sale_vals_raw = sorted([str(x).strip() for x in show["Sale_phu_trach"].dropna().unique() if str(x).strip()]) if "Sale_phu_trach" in show.columns else []
        sale_disp_opts = ["Tất cả"] + [f"{s} - {nv_name_map[s]}" if s in nv_name_map and nv_name_map[s] else s for s in sale_vals_raw]
        sel_kh_sale = kc2.selectbox("Sale phụ trách", sale_disp_opts, key="f_kh_sale")

        kv_opts = ["Tất cả"] + sorted([str(x).strip() for x in show["Khu_vuc"].dropna().unique() if str(x).strip()]) if "Khu_vuc" in show.columns else ["Tất cả"]
        sel_kh_kv = kc3.selectbox("Khu vực", kv_opts, key="f_kh_kv")

        tt_opts = ["Tất cả"] + sorted([str(x).strip() for x in show["Trang_thai"].dropna().unique() if str(x).strip()]) if "Trang_thai" in show.columns else ["Tất cả"]
        sel_kh_tt = kc4.selectbox("Trạng thái", tt_opts, key="f_kh_tt")

    total_kh_all = len(show)
    if kh_q.strip() and not show.empty:
        q_k = kh_q.strip().lower()
        m_k = pd.Series(False, index=show.index)
        for col_s in ["Ma_KH", "Ten_NPP", "Khu_vuc"]:
            if col_s in show.columns:
                m_k = m_k | show[col_s].astype(str).str.lower().str.contains(q_k, na=False)
        show = show[m_k]
    if sel_kh_sale != "Tất cả" and "Sale_phu_trach" in show.columns:
        ma_sale_sel = sel_kh_sale.split(" - ")[0].strip()
        show = show[show["Sale_phu_trach"].astype(str).str.strip() == ma_sale_sel]
    if sel_kh_kv != "Tất cả" and "Khu_vuc" in show.columns:
        show = show[show["Khu_vuc"].astype(str).str.strip() == sel_kh_kv]
    if sel_kh_tt != "Tất cả" and "Trang_thai" in show.columns:
        show = show[show["Trang_thai"].astype(str).str.strip() == sel_kh_tt]

    st.caption(f"Đang hiển thị **{len(show)}/{total_kh_all}** khách hàng (NPP).")
    st.dataframe(show, hide_index=True, use_container_width=True)
