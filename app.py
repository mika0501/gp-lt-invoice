import io
import re
import pandas as pd
import pdfplumber
import streamlit as st

st.set_page_config(
    page_title="GP Cargo Local Truck Transfer 發票擷取工具",
    page_icon="🧾",
    layout="wide",
)
st.title("🧾 GP Cargo Local Truck Transfer 發票自動轉 Excel 工具")
st.caption(
    "專為 Local Truck Transfer（如 LT261102-02-FP）格式設計：精準擷取 INVOICE #、Invoice date、TOTAL 純數字，並展開 A 區 BOL 與 SKU！"
)


def parse_lt_invoice(file_bytes, filename):
    """解析 Local Truck Transfer 格式 GP Cargo 發票"""
    full_text = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page in pdf.pages:
            t = page.extract_text() or ""
            full_text += t + "\n"

    # ================= 1. INVOICE NUMBER =================
    # 鎖定 LT 開頭或包含連字號的發票號碼（如 LT261102-02-FP），絕不抓門牌 9805 或 Delta
    invoice_number = ""
    lt_match = re.search(
        r"\b(LT\d{4,10}(?:\s*-\s*[A-Za-z0-9]+)+)\b", full_text, re.IGNORECASE
    )
    if lt_match:
        invoice_number = re.sub(r"\s+", "", lt_match.group(1)).strip()
    else:
        gen_match = re.search(
            r"\b([A-Z]{2}\d{4,8}\s*-\s*[A-Za-z0-9\-]+)\b", full_text
        )
        if gen_match:
            invoice_number = re.sub(r"\s+", "", gen_match.group(1)).strip()
        else:
            inv_num_match = re.search(
                r"\b(\d{6,8}\s*-\s*[A-Za-z0-9]{1,5})\b", full_text
            )
            if inv_num_match:
                invoice_number = re.sub(r"\s+", "", inv_num_match.group(1)).strip()

    # ================= 2. INVOICE DATE =================
    # 優先抓取螢光筆標記的 Invoice date:
    date_match = re.search(
        r"Invoice\s*date\s*[:：]?\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
        full_text,
        re.IGNORECASE,
    )
    if not date_match:
        date_match = re.search(
            r"\bDATE\s*\n?\s*([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
            full_text,
            re.IGNORECASE,
        )
    invoice_date = date_match.group(1).strip() if date_match else ""

    # ================= 3. TOTAL AMOUNT =================
    # 使用 (?<!sub)TOTAL 排除 subtotal，並取最後一個總計金額，轉為純數字 float
    total_matches = re.findall(
        r"(?<!sub)\bTOTAL\s*[:：]?\s*\$?\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{2})?|\d+)",
        full_text,
        re.IGNORECASE,
    )
    total_amount = None
    if total_matches:
        val_str = total_matches[-1].replace(",", "").strip()
        try:
            total_amount = float(val_str)
        except ValueError:
            total_amount = None

    # ================= 4. 鎖定 A. Local Truck Transfer 區塊提取 BOL 與 SKU =================
    detail_items = []

    section_a_match = re.search(
        r"A\.\s*Local\s*Truck\s*Transfer(.*?)(?=Local\s*truck\s*transfer\s*-|Drop\s*trailer\s*fee|B\.\s*Warehouse\s*Handling|$)",
        full_text,
        re.DOTALL | re.IGNORECASE,
    )
    section_a_text = section_a_match.group(1) if section_a_match else full_text

    # 合併可能因欄位太窄而斷行的連字號 SKU（如 CLSCU-AA401-\nS -> CLSCU-AA401-S）
    section_a_clean = re.sub(r"-\s*\n\s*", "-", section_a_text)

    for line in section_a_clean.splitlines():
        line = line.strip()
        # 情況 A：標準 4 欄結構（項次 BOL# ORDER# SKU 路線...）
        row_match = re.match(
            r"^\d{1,3}\s+([A-Za-z0-9\-]+)\s+([A-Za-z0-9\-]+)\s+([A-Za-z0-9\-_/\.]+)\s+",
            line,
        )
        if row_match:
            bol_val = row_match.group(1).strip()
            sku_val = re.sub(
                r"^SKU#?\s*", "", row_match.group(3).strip(), flags=re.IGNORECASE
            )
            detail_items.append({"BOL": bol_val, "SKU": sku_val})
        else:
            # 情況 B 備援：若中間 ORDER# 欄位為空（項次 BOL# SKU 路線...）
            row_short = re.match(
                r"^\d{1,3}\s+([A-Za-z0-9\-]+)\s+([A-Za-z0-9\-_/\.]+)\s+(?:Delta|[A-Za-z0-9\-]+\s*->)",
                line,
                re.IGNORECASE,
            )
            if row_short:
                bol_val = row_short.group(1).strip()
                sku_val = re.sub(
                    r"^SKU#?\s*", "", row_short.group(2).strip(), flags=re.IGNORECASE
                )
                detail_items.append({"BOL": bol_val, "SKU": sku_val})

    if not detail_items:
        detail_items.append({"BOL": "", "SKU": ""})

    # 組裝展開列：第 1 列放主檔資訊，第 2 列起留空
    rows = []
    for i, item in enumerate(detail_items):
        if i == 0:
            rows.append({
                "FILENAME": filename,
                "INVOICE NUMBER": invoice_number,
                "INVOICE DATE": invoice_date,
                "TOTAL AMOUNT": total_amount,
                "BOL": item["BOL"],
                "SKU": item["SKU"],
            })
        else:
            rows.append({
                "FILENAME": "",
                "INVOICE NUMBER": "",
                "INVOICE DATE": "",
                "TOTAL AMOUNT": None,
                "BOL": item["BOL"],
                "SKU": item["SKU"],
            })

    return rows, full_text


# ==================== 操作介面 ====================
col1, col2 = st.columns(2)

with col1:
    st.markdown("### 步驟 1：(選填) 上傳先前整理好的 Excel")
    existing_file = st.file_uploader(
        "若要將新發票資料接續累加至既有 Excel，請在此上傳",
        type=["xlsx", "xls"],
        key="existing_excel",
    )

with col2:
    st.markdown("### 步驟 2：上傳 PDF 發票檔案")
    uploaded_files = st.file_uploader(
        "請選擇或拖曳 PDF 發票（支援多個檔案同時拖入）",
        type=["pdf"],
        accept_multiple_files=True,
        key="pdf_files",
    )

if uploaded_files:
    all_rows = []
    debug_texts = {}
    progress_bar = st.progress(0)

    for i, file in enumerate(uploaded_files):
        file_rows, raw_txt = parse_lt_invoice(file.read(), file.name)
        all_rows.extend(file_rows)
        debug_texts[file.name] = raw_txt
