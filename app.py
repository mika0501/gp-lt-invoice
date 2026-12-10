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
st.title("🧾 GP Cargo Local Truck Transfer 發票自動轉 Excel 工具（極速版）")
st.caption(
    "自動鎖定第 1 頁發票主頁（跳過後方大型掃描附件避免卡頓），精準擷取 INVOICE #、Invoice date、TOTAL 純數字，並展開 A 區 BOL 與 SKU！"
)


def parse_lt_invoice(file_bytes, filename):
    """僅解析第 1 頁（發票主頁），避免後方大型掃描簽收單導致記憶體卡死"""
    full_text = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        if len(pdf.pages) > 0:
            # 僅讀取第 1 頁發票主頁，速度提升 10 倍且不吃記憶體
            full_text = pdf.pages[0].extract_text() or ""

    # ================= 1. INVOICE NUMBER =================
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
    section_a_clean = re.sub(r"-\s*\n\s*", "-", section_a_text)

    for line in section_a_clean.splitlines():
        line = line.strip()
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
        progress_bar.progress((i + 1) / len(uploaded_files))

    new_df = pd.DataFrame(all_rows)

    if existing_file:
        try:
            old_df = pd.read_excel(existing_file)
            final_df = pd.concat([old_df, new_df], ignore_index=True)
            st.success(
                f"🎉 成功解析 {len(uploaded_files)} 份發票（共展開 {len(new_df)} 列明細），並累加至現有 Excel！目前共 {len(final_df)} 列。"
            )
        except Exception as e:
            st.error(f"讀取既有 Excel 失敗: {e}")
            final_df = new_df
    else:
        final_df = new_df
        st.success(
            f"🎉 成功解析 {len(uploaded_files)} 份發票（共展開 {len(new_df)} 列明細資料）！"
        )

    st.subheader("📊 擷取結果預覽")
    st.dataframe(final_df, use_container_width=True)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False, sheet_name="GP_LT_Invoices")
    excel_data = output.getvalue()

    st.download_button(
        label="📥 下載整理好的 Excel 檔案 (.xlsx)",
        data=excel_data,
        file_name="GP_Cargo_LT發票整理.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    with st.expander("🔍 檢視第 1 頁原始抽出文字（除錯用）"):
        sel_file = st.selectbox("選擇檔案：", list(debug_texts.keys()))
        st.text_area("原始文字內容：", value=debug_texts[sel_file], height=220)
