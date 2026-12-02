import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import html
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import google.generativeai as genai
import json
import tempfile
import re
import datetime
import io
import os
import time
import mimetypes
import zipfile
import openpyxl
from openpyxl.styles import Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    API_KEY = st.secrets["GEMINI_API_KEY"]
    genai.configure(api_key=API_KEY)
except FileNotFoundError:
    st.error("Файл secrets.toml не знайдено.")
    st.stop()
except KeyError:
    st.error("Змінна GEMINI_API_KEY не знайдена у secrets.toml.")
    st.stop()

st.set_page_config(page_title="WHO Warehouse OCR", layout="wide", page_icon="📦")

# --- Повний список реквесторів ---
BASE_REQUESTERS = [
    "",
    "Anastasiia SCHERBAKOVA",
    "Andrii DERECHA",
    "Andrii SKIPALSKYI",
    "Arkadii VODIANYK",
    "Artem SKRYPNYK",
    "Ayadil SAPARBEKOV",
    "Denise Assaf",
    "Dorin ROTARU",
    "Ihor PAVLOVICH",
    "Ivan KUZMINSKYI",
    "Jacek BURCZY",
    "Kamal AKBAROV",
    "Kateryna BARABASH",
    "Marharyta HROMOVA",
    "Marta WNOROWSKA",
    "MARTINEZ ANICETO, Julio Maria",
    "Oleksandr SUVOROV",
    "Oleksandr Tsybulnyk",
    "Oleksandra Antonova",
    "Oleksii KOSTIUCHENKOV",
    "Riza IKRANBEGIIN",
    "Ruslan TROSHKIN",
    "Simon BEAMISH",
    "Taras ZHURBA",
    "Vladyslav PASTUSHENKO",
    "Volodymyr GOLYK",
    "Yevgenii GRECHUKHA",
    "Yurii ZHYHARIEV",
    "YUSHCHUK, Alla"
]

if 'requesters_list' not in st.session_state:
    st.session_state['requesters_list'] = sorted(list(set(BASE_REQUESTERS)))

def api_call_with_retry(func, *args, **kwargs):
    max_retries = 3
    for attempt in range(max_retries):
        try:
            return func(*args, **kwargs)
        except Exception as e:
            error_str = str(e)
            if "429" in error_str or "Quota exceeded" in error_str:
                if attempt < max_retries - 1:
                    match = re.search(r'retry_delay\s*\{\s*seconds:\s*(\d+)\s*\}', error_str)
                    wait_time = int(match.group(1)) + 5 if match else 20
                    st.toast(f"⏳ Ліміт API. Очікування {wait_time} сек... (Спроба {attempt + 1}/{max_retries})")
                    time.sleep(wait_time)
                else:
                    raise e
            else:
                raise e

def process_document_with_gemini(file_path):
    try:
        uploaded_doc = api_call_with_retry(genai.upload_file, path=file_path)
        model = genai.GenerativeModel(model_name="gemini-2.5-flash")
        prompt = """
        You are a logistics and medical translation assistant at WHO. Analyze the scanned warehouse documents.
        Look specifically for "The Discrepancy report" (Акт про невідповідність товару) or standard Invoices/Waybills.
        Extract the general document information and ALL listed items.
        Return STRICTLY in VALID JSON format.

        Rules for specific fields:
        - "po_number": Extract ONLY the numeric part of the Purchase Order. Remove any trailing spaces.
        - "exp_date": Format strictly as DD.MM.YYYY.
        - "item_name_ukr": MANDATORY FIELD. You MUST provide a professional and accurate Ukrainian translation for EVERY item listed. Use standardized medical, pharmaceutical, and logistical terminology approved by the World Health Organization (WHO) and the Ministry of Health of Ukraine (МОЗ України). Do not leave this empty under any circumstances.

        Format the output as a valid JSON object with this structure:
        {
            "act_number": "Extract if present",
            "po_number": "Numeric part only",
            "supplier_name": "Supplier or vendor name",
            "invoice_info": "Invoice/Waybill number and date",
            "number_of_parcels": "Total number of parcels/pallets/boxes",
            "items": [
                {
                    "item_name_eng": "FULL English description",
                    "item_name_ukr": "Accurate Ukrainian translation (WHO/МОЗ terminology)",
                    "who_item_code": "Extract if present",
                    "who_catalogue_item_name": "Extract if present",
                    "batch": "Batch/Lot number",
                    "exp_date": "Strictly DD.MM.YYYY",
                    "quantity": "Numeric quantity"
                }
            ],
            "remarks_list": [{"item_name": "", "batch": "", "qty": "", "inconsistency_desc": ""}]
        }
        """
        response = api_call_with_retry(model.generate_content, [prompt, uploaded_doc])
        json_text = response.text
        json_match = re.search(r'```json\n(.*?)\n```', json_text, re.DOTALL)
        if json_match:
            json_text = json_match.group(1)
        data = json.loads(json_text)
        
        manual_fields = ["or_number", "project", "task", "award", "award_end_date", "donor", "requester"]
        for field in manual_fields:
            if field not in data:
                data[field] = ""
        
        data["wh"] = "Biocon"  # Сталий склад
                
        if "items" not in data or not isinstance(data["items"], list):
            data["items"] = []
            
        return data
    except Exception as e:
        st.error(f"OCR Error: {e}")
        return {}

def process_packing_lists(file_paths):
    try:
        model = genai.GenerativeModel(model_name="gemini-2.5-flash")
        prompt = """
        You are a logistics data extraction assistant. Analyze packing list images representing multiple boxes on a pallet.
        Extract the general module information and ALL listed items across all provided pages.
        Always translate the English item description to Ukrainian for the 'item_description_ukr' field. Use WHO and МОЗ України terminology.
        If any data is missing on the document, leave the value empty ("").
        Dates must be strictly in DD.MM.YYYY format.

        Format the output STRICTLY as a valid JSON object with the following structure:
        {
          "module_name": "Extract the overall module or kit name (e.g., IEHK 2017, NCDK 2022 MODULE MEDICINES)",
          "module_batch": "Extract the overall module batch number (e.g., MPL00010680)",
          "items": [
            {
              "carton_no": "Carton or box number",
              "item_no": "Item code or number",
              "quantity": "Numeric quantity",
              "packing_unit": "UOM or packing unit (e.g., pack, vial, kit)",
              "item_description_ukr": "Accurate Ukrainian translation of the item description (WHO/МОЗ terminology)",
              "item_description_eng": "Full English item description",
              "batch_no": "Item batch number",
              "man_date": "Manufacturing date",
              "exp_date": "Expiry date"
            }
          ]
        }
        """
        content_request = [prompt]
        for fp in file_paths:
            mime_type, _ = mimetypes.guess_type(fp)
            if mime_type == 'application/pdf':
                uploaded_doc = api_call_with_retry(genai.upload_file, path=fp)
                content_request.append(uploaded_doc)
                time.sleep(2)
            else:
                with open(fp, "rb") as f:
                    doc_data = f.read()
                content_request.append({"mime_type": mime_type or "image/jpeg", "data": doc_data})
        response = api_call_with_retry(model.generate_content, content_request)
        json_text = response.text
        json_match = re.search(r'```json\n(.*?)\n```', json_text, re.DOTALL)
        if json_match:
            json_text = json_match.group(1)
        data = json.loads(json_text)
        return data
    except Exception as e:
        st.error(f"Packing List OCR Error: {e}")
        return {}

def set_cell_text(cell, text, bold=False):
    cell.text = ""
    run = cell.paragraphs[0].add_run(str(text))
    run.bold = bold

def get_total_quantity(items):
    try:
        total = sum(float(str(i.get('Quantity', '0')).replace(',', '.').replace(' ', '')) for i in items if str(i.get('Quantity', '')).strip())
        return str(int(total)) if total.is_integer() else str(total)
    except Exception:
        return "See attached list"

def generate_files_in_memory(data, items_df, remarks_df):
    po_clean = str(data.get('po_number', 'XXX')).strip()
    act_clean = str(data.get('act_number', 'XXX')).strip()
    base_name = f"ACT_{act_clean}_PO_{po_clean}".replace("/", "-")
    
    excel_rows = []
    for _, item in items_df.iterrows():
        excel_rows.append({
            "ACT": act_clean, "PO": po_clean, "OR": data.get('or_number'),
            "Item Name [UKR]": item.get('Item Name [UKR]', ''), 
            "Item Name [ENG]": item.get('Item Name [ENG]', ''),
            "WHO Item code": item.get('WHO Item code', ''), 
            "WHO Catalogue Item Name": item.get('WHO Catalogue Item Name', ''),
            "Batch": item.get('Batch', ''), 
            "Exp.date": item.get('Exp.date', ''), 
            "Quantity": item.get('Quantity', ''), 
            "Project": data.get('project'), "Task": data.get('task'), "Award": data.get('award'), 
            "Award end date": data.get('award_end_date'), "Donor": data.get('donor'), 
            "Requester": data.get('requester'), "WH": data.get('wh')
        })
        
    excel_buffer = io.BytesIO()
    df = pd.DataFrame(excel_rows)
    # Гарантуємо правильний порядок колонок
    cols_order = ["ACT", "PO", "OR", "Item Name [UKR]", "Item Name [ENG]", "WHO Item code", "WHO Catalogue Item Name", "Batch", "Exp.date", "Quantity", "Project", "Task", "Award", "Award end date", "Donor", "Requester", "WH"]
    df = df.reindex(columns=cols_order)
    
    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='WRR')
        worksheet = writer.sheets['WRR']
        
        header_fill = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        for row in worksheet.iter_rows(min_row=2, max_row=worksheet.max_row):
            for cell in row:
                cell.border = thin_border
                col_name = df.columns[cell.column - 1]
                if col_name in ["Item Name [UKR]", "Item Name [ENG]", "WHO Catalogue Item Name"]:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif col_name == "Donor":
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

        for i, col in enumerate(df.columns):
            col_letter = get_column_letter(i + 1)
            col_len = max([len(str(x)) for x in df[col].values] + [len(str(col))])
            worksheet.column_dimensions[col_letter].width = min(col_len + 2, 50)

        worksheet.auto_filter.ref = worksheet.dimensions

    excel_buffer.seek(0)
    
    word_buffer = io.BytesIO()
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(12)
    style.paragraph_format.space_after = Pt(12)
    style.paragraph_format.line_spacing = 1.15
    
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.add_run('WORLD HEALTH ORGANIZATION\n').bold = True
    p_title.runs[0].font.size = Pt(16)
    p_title.add_run('RECEIVING REPORT AND ACCEPTANCE INFORMATION').bold = True
    p_title.runs[1].font.size = Pt(14)
    doc.add_paragraph()
    
    header_table = doc.add_table(rows=6, cols=2)
    set_cell_text(header_table.cell(0, 0), "Purchase Order Number:")
    set_cell_text(header_table.cell(0, 1), po_clean)
    set_cell_text(header_table.cell(1, 0), "Registration Number:")
    set_cell_text(header_table.cell(1, 1), f"{data.get('invoice_info', '')}")
    set_cell_text(header_table.cell(2, 0), "Number of items Received:")
    
    total_qty_str = get_total_quantity(items_df.to_dict('records'))
    set_cell_text(header_table.cell(2, 1), total_qty_str)
    
    set_cell_text(header_table.cell(3, 0), "Number of Parcels Received:")
    set_cell_text(header_table.cell(3, 1), f"{data.get('number_of_parcels', '')}")
    set_cell_text(header_table.cell(4, 0), "Item received (check one):")
    set_cell_text(header_table.cell(4, 1), "All [ ] ; Partial [ ]")
    set_cell_text(header_table.cell(5, 0), "Supplier name:")
    set_cell_text(header_table.cell(5, 1), f"{data.get('supplier_name', '')}")
    doc.add_paragraph()
    
    p_decl = doc.add_paragraph()
    p_decl.add_run('DECLARATION').bold = True
    doc.add_paragraph("The consignment against the above-mentioned PO has been received, invoice, packing list and other shipping documents are attached.")
    
    current_date = datetime.datetime.now().strftime("%d.%m.%Y")
    sign_table = doc.add_table(rows=4, cols=2)
    set_cell_text(sign_table.cell(0, 0), "Name of receiver:")
    set_cell_text(sign_table.cell(0, 1), "Oleksandr Tsybulnyk")
    set_cell_text(sign_table.cell(1, 0), "Title:")
    set_cell_text(sign_table.cell(1, 1), "Storekeeper")
    set_cell_text(sign_table.cell(2, 0), "Signature:")
    set_cell_text(sign_table.cell(2, 1), "")
    set_cell_text(sign_table.cell(3, 0), "Date:")
    set_cell_text(sign_table.cell(3, 1), current_date)
    doc.add_paragraph()
    
    p_remarks = doc.add_paragraph()
    p_remarks.add_run('Remarks:').bold = True
    
    if not remarks_df.empty and str(remarks_df.iloc[0].get('Inconsistency description', '')).strip():
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        headers = ['Name', 'Batch#', 'Qty', 'Inconsistency']
        for i, h in enumerate(headers): set_cell_text(table.cell(0, i), h, True)
        for _, r in remarks_df.iterrows():
            row_cells = table.add_row().cells
            row_cells[0].text = str(r.get('Item Name', ''))
            row_cells[1].text = str(r.get('Batch', ''))
            row_cells[2].text = str(r.get('Quantity', ''))
            row_cells[3].text = str(r.get('Inconsistency description', ''))
    else:
        doc.add_paragraph("None")

    doc.save(word_buffer)
    word_buffer.seek(0)
    
    return excel_buffer, word_buffer, po_clean, base_name


# --- Tab 3: DP Matrix to Microsoft Lists / Power BI (Pure Python, no Gemini API) ---
DP_COLS_ORDER = [
    "PO_Number", "Order_Request", "Requestor", "EDRPOU", "ProjectName", "Supplier", "Region",
    "Location", "Location_UA", "Recipient", "Recipient_UA",
    "Contact_Name", "Contact_Phone", "Contact_Position", "Contact_Email",
    "Deadline", "Stage", "WaybillReceived", "ActReceived", "Comment"
]

OBLAST_MAP = {
    "cherkasy": "Cherkasy Oblast", "chernihiv": "Chernihiv Oblast",
    "chernivtsi": "Chernivtsi Oblast", "dnipropetrovsk": "Dnipropetrovsk Oblast",
    "dnipro": "Dnipropetrovsk Oblast", "kryvyi rih": "Dnipropetrovsk Oblast",
    "kamianske": "Dnipropetrovsk Oblast", "nikopol": "Dnipropetrovsk Oblast",
    "pavlohrad": "Dnipropetrovsk Oblast", "samar": "Dnipropetrovsk Oblast",
    "donetsk": "Donetsk Oblast", "kramatorsk": "Donetsk Oblast",
    "sloviansk": "Donetsk Oblast", "pokrovsk": "Donetsk Oblast",
    "ivano-frankivsk": "Ivano-Frankivsk Oblast", "kharkiv": "Kharkiv Oblast",
    "merefa": "Kharkiv Oblast", "izium": "Kharkiv Oblast", "lozova": "Kharkiv Oblast",
    "kherson": "Kherson Oblast", "khmelnytskyi": "Khmelnytskyi Oblast",
    "kirovohrad": "Kirovohrad Oblast", "kropyvnytskyi": "Kirovohrad Oblast",
    "kyiv": "Kyiv Oblast", "brovary": "Kyiv Oblast", "bila tserkva": "Kyiv Oblast",
    "luhansk": "Luhansk Oblast", "lviv": "Lviv Oblast",
    "mykolaiv": "Mykolaiv Oblast", "odesa": "Odesa Oblast", "odessa": "Odesa Oblast",
    "podilsk": "Odesa Oblast", "izmail": "Odesa Oblast",
    "poltava": "Poltava Oblast", "kremenchuk": "Poltava Oblast",
    "rivne": "Rivne Oblast", "sumy": "Sumy Oblast", "romny": "Sumy Oblast",
    "konotop": "Sumy Oblast", "shostka": "Sumy Oblast", "okhtyrka": "Sumy Oblast",
    "ternopil": "Ternopil Oblast", "vinnytsia": "Vinnytsia Oblast",
    "volyn": "Volyn Oblast", "lutsk": "Volyn Oblast",
    "zakarpattia": "Zakarpattia Oblast", "uzhhorod": "Zakarpattia Oblast",
    "zaporizhzhia": "Zaporizhzhia Oblast", "zhytomyr": "Zhytomyr Oblast"
}

def _dp_clean_line(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r'[\r\n\t]+', ' ', str(val)).strip()

def _dp_split_bilingual(text):
    text = _dp_clean_line(text)
    if not text:
        return "", ""
    matches = list(re.finditer(r'\s+/\s+', text))
    if not matches:
        has_cyr = bool(re.search(r'[А-Яа-яІіЇїЄєҐґ]', text))
        return ("", text) if has_cyr else (text, "")
    for m in reversed(matches):
        left = text[:m.start()].strip()
        right = text[m.end():].strip()
        has_cyr_left = bool(re.search(r'[А-Яа-яІіЇїЄєҐґ]', left))
        has_cyr_right = bool(re.search(r'[А-Яа-яІіЇїЄєҐґ]', right))
        if not has_cyr_left and has_cyr_right:
            return left, right
    m = matches[-1]
    left = text[:m.start()].strip()
    right = text[m.end():].strip()
    has_cyr_right = bool(re.search(r'[А-Яа-яІіЇїЄєҐґ]', right))
    return left, (right if has_cyr_right else "")

def _dp_normalize_edrpou(val):
    if val is None or str(val).strip() == "":
        return "", "Порожній ЄДРПОУ"
    s = str(val).strip()
    if re.fullmatch(r'\d+\.0', s):
        s = s[:-2]
    digits = re.sub(r'\D', '', s)
    if not digits:
        return s, f"Некоректний ЄДРПОУ: {s}"
    if len(digits) < 8:
        return digits.zfill(8), None
    if len(digits) > 8:
        return digits, f"ЄДРПОУ > 8 цифр: {digits}"
    return digits, None

def _dp_parse_address(addr_raw):
    en, ua = _dp_split_bilingual(addr_raw)
    region = ""
    m_obl = re.search(r'([A-Za-z\-]+\s+Oblast)', en, re.IGNORECASE)
    if m_obl:
        region = m_obl.group(1)
    else:
        en_low = en.lower()
        for k, v in OBLAST_MAP.items():
            if re.search(r'\b' + re.escape(k) + r'\b', en_low):
                region = v
                break

    en_clean = en.split(';')[-1] if ';' in en else en
    parts = [p.strip() for p in en_clean.split(',')]
    loc_en_parts = []
    for i, p in enumerate(parts):
        if i == 0:
            continue
        if re.fullmatch(r'\d{5}', p):
            continue
        if p.lower() in ('ukraine', 'україна'):
            continue
        if 'oblast' in p.lower():
            continue
        if p:
            loc_en_parts.append(p)
    loc_en = ", ".join(loc_en_parts)

    loc_ua = ""
    if ua:
        ua_parts = []
        m_city = re.search(r'(?:м\.|смт\.?|с\.)\s*[А-ЯІЇЄҐа-яіїєґ\'\-ʼ]+(?:\s+[А-ЯІЇЄҐ][а-яіїєґ\'\-ʼ]+)?', ua)
        if m_city:
            ua_parts.append(m_city.group(0).strip())
        m_raion = re.search(r'[А-ЯІЇЄҐ][а-яіїєґ\'\-ʼ]+\s+(?:р-н|район)', ua)
        if m_raion:
            ua_parts.append(m_raion.group(0).strip())
        loc_ua = ", ".join(ua_parts)
    return region, loc_en, loc_ua

def _dp_parse_contact(contact_raw):
    contact_str = _dp_clean_line(contact_raw)
    en, ua = _dp_split_bilingual(contact_str)
    m_email = re.search(r'[\w\.\-\+]+@[\w\.\-]+\.\w+', contact_str)
    email = m_email.group(0) if m_email else ""

    source_text = ua if ua else en
    if email:
        source_text = source_text.replace(email, '').strip(' ,;')

    m_phone = re.search(r'(\+?38\s?0[\d\s\-\(\)]{7,16}|\b0\d{2}[\d\s\-]{7,10})', source_text)
    phone_raw = m_phone.group(0).strip() if m_phone else ""
    digits = re.sub(r'\D', '', phone_raw)
    phone_warn = None
    if digits:
        if len(digits) == 12 and digits.startswith('380'):
            phone = f"+{digits[:3]} {digits[3:5]} {digits[5:8]} {digits[8:10]} {digits[10:12]}"
        elif len(digits) == 10 and digits.startswith('0'):
            digits = '38' + digits
            phone = f"+{digits[:3]} {digits[3:5]} {digits[5:8]} {digits[8:10]} {digits[10:12]}"
        else:
            phone = phone_raw
            phone_warn = f"Нестандартний телефон ({len(digits)} цифр): {phone_raw}"
    else:
        phone = ""
        phone_warn = "Відсутній номер телефону"

    if phone_raw:
        source_text = source_text.replace(phone_raw, '').strip(' ,;')

    if ',' in source_text:
        name_ua, pos_ua = source_text.split(',', 1)
        name_ua = name_ua.strip(' ,;')
        pos_ua = pos_ua.strip(' ,;')
    else:
        words = source_text.split()
        if len(words) > 3:
            name_ua = " ".join(words[:3])
            pos_ua = " ".join(words[3:])
        else:
            name_ua = source_text
            pos_ua = ""
    return name_ua, pos_ua, phone, email, phone_warn

def extract_project_from_dp_filename(filename):
    m = re.search(r'(?:20\d{2}[_\-\s]+)?DP[_\-\s]+([A-Za-z0-9\-]+)', filename, re.IGNORECASE)
    return m.group(1).upper() if m else ""

def parse_dp_matrix_excel(file_bytes, sheet_name, order_request, requestor, project_name, supplier, deadline_date, stage):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb[sheet_name]

    row_rec, row_edrpou, row_addr, row_cont, row_hdr = None, None, None, None, None
    label_col = None
    po_col = 1

    max_scan_r = min(ws.max_row, 20)
    max_scan_c = min(ws.max_column, 15)
    for r in range(1, max_scan_r + 1):
        for c in range(1, max_scan_c + 1):
            val = str(ws.cell(r, c).value or "").strip().lower()
            if not val:
                continue
            if ("official legal name" in val or "назва отримувача" in val) and row_rec is None:
                row_rec = r
                label_col = c
            elif ("edrpou" in val or "єдрпоу" in val) and row_edrpou is None:
                row_edrpou = r
            elif ("address" in val or "адреса" in val) and row_addr is None:
                row_addr = r
            elif ("contact person" in val or "контактна особа" in val) and row_cont is None:
                row_cont = r
            elif ("who po" in val or "po#" in val) and row_hdr is None:
                row_hdr = r
                po_col = c

    row_rec = row_rec or 1
    row_edrpou = row_edrpou or 2
    row_addr = row_addr or 3
    row_cont = row_cont or 4
    row_hdr = row_hdr or 5
    start_col = (label_col + 1) if label_col else 8

    rows = []
    warnings = []
    skipped_zero = []

    for c in range(start_col, ws.max_column + 1):
        col_letter = get_column_letter(c)
        raw_name = ws.cell(row_rec, c).value
        if raw_name is None or str(raw_name).strip() == "":
            continue

        total_qty = 0.0
        po_set = []
        for r in range(row_hdr + 1, ws.max_row + 1):
            q_val = ws.cell(r, c).value
            qty = 0.0
            if isinstance(q_val, (int, float)):
                qty = float(q_val)
            elif isinstance(q_val, str) and q_val.strip():
                try:
                    qty = float(q_val.replace(',', '.').strip())
                except ValueError:
                    qty = 0.0
            if qty > 0:
                total_qty += qty
                po_val = _dp_clean_line(ws.cell(r, po_col).value)
                if po_val and po_val not in po_set:
                    po_set.append(po_val)

        rec_en, rec_ua = _dp_split_bilingual(raw_name)
        label_short = rec_ua or rec_en or f"Стовпець {col_letter}"

        if total_qty <= 0:
            skipped_zero.append(f"{col_letter}: {label_short}")
            continue

        edrpou, edrpou_warn = _dp_normalize_edrpou(ws.cell(row_edrpou, c).value)
        region, loc_en, loc_ua = _dp_parse_address(ws.cell(row_addr, c).value)
        cname, cpos, cphone, cemail, phone_warn = _dp_parse_contact(ws.cell(row_cont, c).value)

        row_warns = []
        if edrpou_warn:
            row_warns.append(edrpou_warn)
        if not region:
            row_warns.append("Не визначено Region")
        if not loc_en:
            row_warns.append("Не визначено Location (EN)")
        if not loc_ua:
            row_warns.append("Не визначено Location_UA")
        if not rec_ua:
            row_warns.append("Відсутня українська назва (Recipient_UA)")
        if phone_warn:
            row_warns.append(phone_warn)

        if row_warns:
            warnings.append(f"Стовпець {col_letter} ({label_short}): " + "; ".join(row_warns))

        rows.append({
            "PO_Number": ", ".join(po_set),
            "Order_Request": _dp_clean_line(order_request),
            "Requestor": _dp_clean_line(requestor),
            "EDRPOU": edrpou,
            "ProjectName": _dp_clean_line(project_name),
            "Supplier": _dp_clean_line(supplier),
            "Region": region,
            "Location": loc_en,
            "Location_UA": loc_ua,
            "Recipient": rec_en,
            "Recipient_UA": rec_ua,
            "Contact_Name": cname,
            "Contact_Phone": cphone,
            "Contact_Position": cpos,
            "Contact_Email": cemail,
            "Deadline": deadline_date,
            "Stage": _dp_clean_line(stage),
            "WaybillReceived": "No",
            "ActReceived": "No",
            "Comment": ""
        })

    return pd.DataFrame(rows, columns=DP_COLS_ORDER), warnings, skipped_zero

def _dp_to_date(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None

def generate_dp_excel_in_memory(df_final, excel_date_fmt="mm/dd/yyyy"):
    excel_buffer = io.BytesIO()
    df_export = df_final.reindex(columns=DP_COLS_ORDER).copy()
    for col in DP_COLS_ORDER:
        if col == "Deadline":
            df_export[col] = df_export[col].apply(lambda v: _dp_to_date(v) if _dp_to_date(v) is not None else "")
        else:
            df_export[col] = df_export[col].apply(_dp_clean_line)

    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        df_export.to_excel(writer, index=False, sheet_name='Lists_Import')
        ws = writer.sheets['Lists_Import']

        header_fill = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

        for cell in ws[1]:
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        left_cols = {"Recipient", "Recipient_UA", "Contact_Name", "Contact_Position", "Comment", "Location", "Location_UA"}
        text_force_cols = {"EDRPOU", "Contact_Phone", "PO_Number", "Order_Request"}

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.border = thin_border
                col_name = df_export.columns[cell.column - 1]
                if col_name in text_force_cols:
                    cell.number_format = '@'
                elif col_name == "Deadline":
                    cell.number_format = excel_date_fmt
                if col_name in left_cols:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

        for i, col in enumerate(df_export.columns):
            col_letter = get_column_letter(i + 1)
            col_len = max([len(str(x)) for x in df_export[col].values] + [len(str(col))])
            ws.column_dimensions[col_letter].width = min(col_len + 3, 50)

        if ws.max_row >= 2:
            end_col = get_column_letter(ws.max_column)
            table_ref = f"A1:{end_col}{ws.max_row}"
            tab = Table(displayName="DP_Import_Table", ref=table_ref)
            tab.tableStyleInfo = TableStyleInfo(
                name="TableStyleLight1",
                showFirstColumn=False,
                showLastColumn=False,
                showRowStripes=False,
                showColumnStripes=False
            )
            ws.add_table(tab)

    excel_buffer.seek(0)
    return excel_buffer

def _dp_extract_formatted_rows(df_final, date_fmt="%m/%d/%Y"):
    df_export = df_final.reindex(columns=DP_COLS_ORDER).copy()
    formatted_rows = []
    for _, row in df_export.iterrows():
        cells = []
        for col in DP_COLS_ORDER:
            val = row[col]
            if col == "Deadline":
                dt = _dp_to_date(val)
                cells.append(dt.strftime(date_fmt) if dt else _dp_clean_line(val))
            else:
                cells.append(_dp_clean_line(val))
        formatted_rows.append(cells)
    return formatted_rows

def generate_dp_tsv(df_final, date_fmt="%m/%d/%Y"):
    lines = ["\t".join(cells) for cells in _dp_extract_formatted_rows(df_final, date_fmt=date_fmt)]
    return "\n".join(lines)

def generate_dp_html_table(df_final, date_fmt="%m/%d/%Y"):
    text_force_cols = {"EDRPOU", "Contact_Phone", "PO_Number", "Order_Request"}
    tr_list = []
    for cells in _dp_extract_formatted_rows(df_final, date_fmt=date_fmt):
        td_list = []
        for col_name, cell_val in zip(DP_COLS_ORDER, cells):
            escaped = html.escape(cell_val, quote=True)
            if col_name in text_force_cols:
                td_list.append(f"<td style=\"mso-number-format:'@';\">{escaped}</td>")
            else:
                td_list.append(f'<td>{escaped}</td>')
        tr_list.append("<tr>" + "".join(td_list) + "</tr>")
    return "<html><body><!--StartFragment--><table><tbody>" + "".join(tr_list) + "</tbody></table><!--EndFragment--></body></html>"

def render_dp_copy_table_button(html_table, tsv_text, row_count):
    html_js = json.dumps(html_table).replace("</", "<\\/")
    tsv_js = json.dumps(tsv_text).replace("</", "<\\/")
    component_html = f"""
    <div style="font-family: 'Source Sans Pro', sans-serif; display: flex; flex-direction: column; gap: 8px;">
        <button id="copyTableBtn" style="
            width: 100%;
            padding: 0.6rem 1rem;
            font-size: 1rem;
            font-weight: 600;
            color: #ffffff;
            background-color: #2e7d32;
            border: 1px solid #1b5e20;
            border-radius: 0.5rem;
            cursor: pointer;
        ">📋 Copy {row_count} rows as Table for Microsoft Lists</button>
        <div id="copyStatus" style="font-size: 0.9rem; color: #9e9e9e; min-height: 1.2rem;"></div>
        <div id="hiddenTableHost" style="position: fixed; left: -99999px; top: 0; opacity: 0; pointer-events: none;"></div>
    </div>
    <script>
        const htmlPayload = {html_js};
        const tsvPayload = {tsv_js};
        const btn = document.getElementById("copyTableBtn");
        const statusEl = document.getElementById("copyStatus");
        const host = document.getElementById("hiddenTableHost");

        function copyViaExecCommand() {{
            host.innerHTML = htmlPayload;
            const tableEl = host.querySelector("table");
            if (!tableEl) return false;
            const sel = window.getSelection();
            const range = document.createRange();
            range.selectNode(tableEl);
            sel.removeAllRanges();
            sel.addRange(range);

            let handled = false;
            function onCopy(e) {{
                if (e.clipboardData) {{
                    e.clipboardData.setData("text/html", htmlPayload);
                    e.clipboardData.setData("text/plain", tsvPayload);
                    e.preventDefault();
                    handled = true;
                }}
            }}
            document.addEventListener("copy", onCopy);
            let ok = false;
            try {{
                ok = document.execCommand("copy");
            }} catch (err) {{
                ok = false;
            }} finally {{
                document.removeEventListener("copy", onCopy);
                sel.removeAllRanges();
                host.innerHTML = "";
            }}
            return ok || handled;
        }}

        btn.addEventListener("click", async () => {{
            statusEl.style.color = "#9e9e9e";
            statusEl.textContent = "Копіювання...";
            if (copyViaExecCommand()) {{
                statusEl.style.color = "#4caf50";
                statusEl.textContent = "✅ Скопійовано {row_count} рядків (HTML-таблиця + TSV). У Lists (Імпорт → Сітка) клікніть по Order_Request → стрілка ← → Ctrl+V.";
                return;
            }}
            try {{
                if (navigator.clipboard && window.ClipboardItem) {{
                    const item = new ClipboardItem({{
                        "text/html": new Blob([htmlPayload], {{ type: "text/html" }}),
                        "text/plain": new Blob([tsvPayload], {{ type: "text/plain" }})
                    }});
                    await navigator.clipboard.write([item]);
                    statusEl.style.color = "#4caf50";
                    statusEl.textContent = "✅ Скопійовано {row_count} рядків через Clipboard API. У Lists клікніть по Order_Request → стрілка ← → Ctrl+V.";
                    return;
                }}
            }} catch (err) {{
                statusEl.style.color = "#ef5350";
                statusEl.textContent = "⚠️ Браузер заблокував буфер обміну в iframe. Скористайтеся кнопкою Download Excel вище (дати вже у форматі SharePoint).";
                return;
            }}
            statusEl.style.color = "#ef5350";
            statusEl.textContent = "⚠️ Не вдалося скопіювати автоматично. Скористайтеся кнопкою Download Excel вище.";
        }});
    </script>
    """
    components.html(component_html, height=95)

st.title("📦 WHO Warehouse Automation")

tab1, tab2, tab3 = st.tabs(["📄 WRR Generator", "📋 Packing List OCR", "📊 DP to Lists / Power BI"])

with tab1:
    st.markdown("### 1. Upload WRR Document")
    uploaded_file = st.file_uploader("Upload document scan (PDF, JPG, PNG)", type=['pdf', 'png', 'jpg'], key="wrr_uploader")

    temp_file_path = None
    if uploaded_file is not None:
        with tempfile.NamedTemporaryFile(delete=False, suffix=f".{uploaded_file.name.split('.')[-1]}") as temp_file:
            temp_file.write(uploaded_file.read())
            temp_file_path = temp_file.name

        if st.button("🤖 Process Document via AI", use_container_width=True):
            # Очищення кешу при новому запиті
            for key in ['extracted_data', 'wrr_ready', 'wrr_zip_data']:
                if key in st.session_state: del st.session_state[key]
                
            with st.spinner("Extracting data..."):
                st.session_state['extracted_data'] = process_document_with_gemini(temp_file_path)
                
        if temp_file_path and os.path.exists(temp_file_path):
            os.remove(temp_file_path)

    if 'extracted_data' in st.session_state and st.session_state['extracted_data']:
        data = st.session_state['extracted_data']
        
        with st.expander("✏️ Review and Edit General Data", expanded=True):
            with st.form("data_form"):
                col1, col2 = st.columns(2)
                with col1:
                    act_number = st.text_input("ACT", value=data.get("act_number", ""))
                    po_number = st.text_input("PO", value=data.get("po_number", ""))
                    or_number = st.text_input("OR", value=data.get("or_number", ""))
                    donor = st.text_input("Donor", value=data.get("donor", ""))
                    
                    req_choice = st.selectbox("Select Requester", options=st.session_state['requesters_list'])
                    req_manual = st.text_input("...or type NEW Requester name (will be saved for this session):")
                    final_req = req_manual if req_manual else req_choice
                with col2:
                    project = st.text_input("Project", value=data.get("project", ""))
                    task = st.text_input("Task", value=data.get("task", ""))
                    award = st.text_input("Award", value=data.get("award", ""))
                    award_end_date = st.text_input("Award end date", value=data.get("award_end_date", ""))
                    wh = st.text_input("WH (Warehouse)", value="Biocon")

                st.markdown("---")
                st.markdown("**WRR Specific Fields**")
                supplier_name = st.text_input("Supplier Name", value=data.get("supplier_name", ""))
                invoice_info = st.text_input("Invoice / Waybill", value=data.get("invoice_info", ""))
                number_of_parcels = st.text_input("Number of Parcels", value=data.get("number_of_parcels", ""))
                
                st.markdown("---")
                st.markdown("**📦 Items List (Editable Table)**")
                st.info("You can add, delete, or modify any number of rows directly in the table below.")
                
                items_list = data.get("items", [])
                if not items_list:
                    items_list = [{"item_name_ukr": "", "item_name_eng": "", "who_item_code": "", "who_catalogue_item_name": "", "batch": "", "exp_date": "", "quantity": ""}]
                
                df_items = pd.DataFrame(items_list)
                df_items = df_items.rename(columns={
                    "item_name_ukr": "Item Name [UKR]",
                    "item_name_eng": "Item Name [ENG]",
                    "who_item_code": "WHO Item code",
                    "who_catalogue_item_name": "WHO Catalogue Item Name",
                    "batch": "Batch",
                    "exp_date": "Exp.date",
                    "quantity": "Quantity"
                })
                
                cols = ["Item Name [UKR]", "Item Name [ENG]", "WHO Item code", "WHO Catalogue Item Name", "Batch", "Exp.date", "Quantity"]
                for col in cols:
                    if col not in df_items.columns:
                        df_items[col] = ""
                df_items = df_items[cols]
                
                edited_items_df = st.data_editor(df_items, num_rows="dynamic", use_container_width=True)

                st.markdown("---")
                st.markdown("**⚠️ Remarks Table (Discrepancies)**")
                
                # Жорстко фіксуємо структуру для Remarks Table
                rem_raw = data.get("remarks_list", [])
                if not rem_raw:  # Якщо ШІ повернув порожній список []
                    rem_raw = [{"item_name": "", "batch": "", "qty": "", "inconsistency_desc": ""}]
                    
                df_rem = pd.DataFrame(rem_raw).rename(columns={
                    "item_name": "Item Name", "batch": "Batch", "qty": "Quantity", "inconsistency_desc": "Inconsistency description"
                })
                
                cols_rem = ["Item Name", "Batch", "Quantity", "Inconsistency description"]
                for col in cols_rem:
                    if col not in df_rem.columns:
                        df_rem[col] = ""
                df_rem = df_rem[cols_rem]
                
                edited_remarks = st.data_editor(df_rem, num_rows="dynamic", use_container_width=True)

                submitted = st.form_submit_button("✅ Apply Changes & Generate Files", use_container_width=True)

        if submitted:
            # Збереження нового реквестера
            if final_req and final_req not in st.session_state['requesters_list']:
                st.session_state['requesters_list'].append(final_req)
                st.session_state['requesters_list'].sort()

            final_data = {
                "act_number": act_number, "po_number": po_number, "or_number": or_number,
                "project": project, "task": task, "award": award,
                "award_end_date": award_end_date, "donor": donor, "requester": final_req, 
                "wh": wh, "supplier_name": supplier_name, "invoice_info": invoice_info,
                "number_of_parcels": number_of_parcels
            }
            
            excel_buffer, word_buffer, po_f, base_name = generate_files_in_memory(final_data, edited_items_df, edited_remarks)
            
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                zip_file.writestr(f"{base_name}.xlsx", excel_buffer.getvalue())
                zip_file.writestr(f"WRR_{base_name}.docx", word_buffer.getvalue())
            
            email_items_html = ""
            for _, item in edited_items_df.iterrows():
                email_items_html += f"""<tr>
                <td style="padding: 8px;">{po_f}</td><td style="padding: 8px;">{or_number}</td><td style="padding: 8px;">{final_req}</td><td style="padding: 8px;">{item.get('Item Name [ENG]', '')}</td><td style="padding: 8px;">{item.get('Batch', '')}</td><td style="padding: 8px;">{item.get('Exp.date', '')}</td><td style="padding: 8px;">{item.get('Quantity', '')}</td>
                </tr>"""

            st.session_state['wrr_ready'] = True
            st.session_state['wrr_excel_data'] = excel_buffer.getvalue()
            st.session_state['wrr_word_data'] = word_buffer.getvalue()
            st.session_state['wrr_zip_data'] = zip_buffer.getvalue()
            st.session_state['wrr_base_name'] = base_name
            st.session_state['wrr_po_number'] = po_f
            st.session_state['wrr_email_html'] = f"""
            <div style="font-family: Calibri, Arial, sans-serif; font-size: 14px;">
            <p>Dear Team,</p>
            <p>Please find attached the Warehouse Receiving Report (WRR) and Excel database for PO {po_f}.<br>
            Goods have been successfully received at the {wh} warehouse.<br>
            The data has been extracted and transferred to Farmasoft for balance registration.</p>
            <table border="1" style="border-collapse: collapse; width: 100%; max-width: 1000px; border-color: gray;">
            <tr style="background-color: rgba(128, 128, 128, 0.2);">
            <th style="padding: 8px; text-align: left;">PO</th><th style="padding: 8px; text-align: left;">Order request</th><th style="padding: 8px; text-align: left;">Requester</th><th style="padding: 8px; text-align: left;">Item Name [ENG]</th><th style="padding: 8px; text-align: left;">Batch</th><th style="padding: 8px; text-align: left;">Expiry date</th><th style="padding: 8px; text-align: left;">Quantity Inbound</th>
            </tr>{email_items_html}</table></div>
            """

        if st.session_state.get('wrr_ready'):
            st.success("Files successfully generated!")
            st.markdown("### 2. Download Files")
            col_btn1, col_btn2, col_btn3 = st.columns(3) 
            with col_btn1:
                st.download_button(label="📊 Download Excel", data=st.session_state['wrr_excel_data'], file_name=f"{st.session_state['wrr_base_name']}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            with col_btn2:
                st.download_button(label="📄 Download Word", data=st.session_state['wrr_word_data'], file_name=f"WRR_{st.session_state['wrr_base_name']}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            with col_btn3:
                st.download_button(label="📁 Download Folder (ZIP)", data=st.session_state['wrr_zip_data'], file_name=f"{st.session_state['wrr_base_name']}.zip", mime="application/zip", use_container_width=True)
            
            st.markdown("---")
            st.markdown("### 📧 Email Template")
            st.text_input("Subject:", value=f"Warehouse Receiving Report / PO {st.session_state['wrr_po_number']}")
            st.markdown(st.session_state['wrr_email_html'], unsafe_allow_html=True)
            st.info("💡 Highlight the text and table above, press Ctrl+C (or Copy), and paste it into your email body.")

with tab2:
    st.markdown("### 1. Upload Packing Lists")
    uploaded_pl_files = st.file_uploader("Upload Packing List scans/photos (Select multiple files at once)", type=['pdf', 'png', 'jpg'], accept_multiple_files=True, key="pl_uploader")
    
    if uploaded_pl_files and st.button("🤖 Extract to Excel", use_container_width=True, key="extract_pl"):
        with st.spinner("Processing packing lists via AI..."):
            temp_paths = []
            for f in uploaded_pl_files:
                with tempfile.NamedTemporaryFile(delete=False, suffix=f".{f.name.split('.')[-1]}") as temp_file:
                    temp_file.write(f.read())
                    temp_paths.append(temp_file.name)
            
            pl_data = process_packing_lists(temp_paths)
            
            for path in temp_paths:
                if os.path.exists(path):
                    os.remove(path)
            
            if pl_data and "items" in pl_data and len(pl_data["items"]) > 0:
                df_pl = pd.DataFrame(pl_data["items"])
                
                df_pl = df_pl.rename(columns={
                    "carton_no": "Carton no.",
                    "item_no": "Item no.",
                    "quantity": "Quantity",
                    "packing_unit": "Packing unit",
                    "item_description_ukr": "Item description UKR",
                    "item_description_eng": "Item description ENG",
                    "batch_no": "Batch no.",
                    "man_date": "Man. date",
                    "exp_date": "Exp. date"
                })
                
                cols = ["Carton no.", "Item no.", "Quantity", "Packing unit", "Item description UKR", "Item description ENG", "Batch no.", "Man. date", "Exp. date"]
                for col in cols:
                    if col not in df_pl.columns:
                        df_pl[col] = ""
                df_pl = df_pl[cols]
                
                excel_buffer_pl = io.BytesIO()
                with pd.ExcelWriter(excel_buffer_pl, engine='openpyxl') as writer:
                    df_pl.to_excel(writer, index=False, startrow=2, sheet_name='Packing_List')
                    worksheet = writer.sheets['Packing_List']
                    
                    header_fill = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
                    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                    ukr_col_idx = df_pl.columns.get_loc("Item description UKR") + 1
                    module_name = pl_data.get('module_name', '')
                    module_batch = pl_data.get('module_batch', '')
                    batch_text = f"batch: {module_batch}" if module_batch else ""
                    
                    cell_mod = worksheet.cell(row=1, column=ukr_col_idx, value=module_name)
                    cell_batch = worksheet.cell(row=2, column=ukr_col_idx, value=batch_text)
                    cell_mod.alignment = Alignment(horizontal='left', vertical='center')
                    cell_batch.alignment = Alignment(horizontal='left', vertical='center')

                    for cell in worksheet[3]:
                        cell.fill = header_fill
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        cell.border = thin_border

                    for row in worksheet.iter_rows(min_row=4, max_row=worksheet.max_row):
                        for cell in row:
                            cell.border = thin_border
                            col_name = df_pl.columns[cell.column - 1]
                            if col_name in ["Item description UKR", "Item description ENG"]:
                                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
                            else:
                                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

                    for i, col in enumerate(df_pl.columns):
                        col_letter = get_column_letter(i + 1)
                        col_len = max([len(str(x)) for x in df_pl[col].values] + [len(str(col))])
                        worksheet.column_dimensions[col_letter].width = min(col_len + 2, 50)

                    worksheet.auto_filter.ref = f"A3:{get_column_letter(worksheet.max_column)}{worksheet.max_row}"
                    
                excel_buffer_pl.seek(0)
                
                st.session_state['pl_ready'] = True
                st.session_state['pl_df'] = df_pl
                st.session_state['pl_excel_data'] = excel_buffer_pl.getvalue()
            else:
                st.warning("No items extracted or an error occurred.")

    if st.session_state.get('pl_ready'):
        st.success("Extraction complete! Preview of the data:")
        st.dataframe(st.session_state['pl_df'], use_container_width=True)
        
        st.markdown("### 2. Download Result")
        st.download_button(
            label="📊 Download Formatted Excel Document",
            data=st.session_state['pl_excel_data'],
            file_name="Packing_List.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

with tab3:
    st.markdown("### 1. Upload Distribution Plan (Matrix Excel)")
    uploaded_dp_file = st.file_uploader("Upload DP file (.xlsx)", type=['xlsx'], key="dp_uploader")

    if uploaded_dp_file is not None:
        dp_file_bytes = uploaded_dp_file.getvalue()
        try:
            dp_wb_meta = openpyxl.load_workbook(io.BytesIO(dp_file_bytes), read_only=True)
            dp_sheets = dp_wb_meta.sheetnames
            dp_wb_meta.close()
        except Exception as e:
            st.error(f"Помилка читання Excel: {e}")
            dp_sheets = []

        if dp_sheets:
            default_sheet_idx = dp_sheets.index("all") if "all" in dp_sheets else 0
            auto_project = extract_project_from_dp_filename(uploaded_dp_file.name)

            with st.expander("⚙️ Import Parameters", expanded=True):
                with st.form("dp_params_form"):
                    dp_c1, dp_c2 = st.columns(2)
                    with dp_c1:
                        dp_sheet = st.selectbox("Sheet", options=dp_sheets, index=default_sheet_idx)
                        dp_or = st.text_input("Order Request (OR)", value="", placeholder="напр. 26UKR092")
                        dp_project = st.text_input("ProjectName", value=auto_project)
                        dp_supplier = st.text_input("Supplier", value="WHO")
                    with dp_c2:
                        dp_req_choice = st.selectbox(
                            "Requestor",
                            options=st.session_state['requesters_list'],
                            key="dp_req_select"
                        )
                        dp_req_manual = st.text_input(
                            "...or type NEW Requestor (will be saved for this session):",
                            key="dp_req_manual"
                        )
                        dp_deadline = st.date_input("Deadline", value=datetime.date(datetime.date.today().year, 12, 31))
                        dp_stage = st.text_input("Initial Stage (exact SharePoint Choice)", value="1. Pending Dispatch")

                    parse_dp_submitted = st.form_submit_button("🔄 Parse Matrix to Flat Table", use_container_width=True)

            if parse_dp_submitted:
                dp_final_req = dp_req_manual.strip() if dp_req_manual.strip() else dp_req_choice
                if dp_final_req and dp_final_req not in st.session_state['requesters_list']:
                    st.session_state['requesters_list'].append(dp_final_req)
                    st.session_state['requesters_list'].sort()

                for key in ['dp_parsed_df', 'dp_warnings', 'dp_skipped_zero', 'dp_ready', 'dp_excel_data', 'dp_tsv_data', 'dp_html_data', 'dp_filename']:
                    if key in st.session_state:
                        del st.session_state[key]
                try:
                    df_dp, dp_warns, dp_skipped = parse_dp_matrix_excel(
                        dp_file_bytes, dp_sheet, dp_or, dp_final_req, dp_project, dp_supplier, dp_deadline, dp_stage
                    )
                    st.session_state['dp_parsed_df'] = df_dp
                    st.session_state['dp_warnings'] = dp_warns
                    st.session_state['dp_skipped_zero'] = dp_skipped
                    base_dp_name = os.path.splitext(uploaded_dp_file.name)[0]
                    st.session_state['dp_filename'] = f"Lists_Import_{base_dp_name}.xlsx"
                except Exception as e:
                    st.error(f"DP Parsing Error: {e}")

    if 'dp_parsed_df' in st.session_state and not st.session_state['dp_parsed_df'].empty:
        st.markdown("### 2. Audit & Edit Before Import")
        st.info(f"Розпізнано отримувачів: {len(st.session_state['dp_parsed_df'])}. Ви можете відредагувати клітинки або видалити зайві рядки (напр., уже імпортовані) перед генерацією.")

        if st.session_state.get('dp_skipped_zero'):
            st.info("Пропущено колонки з нульовою кількістю товару: " + ", ".join(st.session_state['dp_skipped_zero']))

        if st.session_state.get('dp_warnings'):
            with st.expander(f"⚠️ Попередження аудиту даних ({len(st.session_state['dp_warnings'])})", expanded=True):
                for w in st.session_state['dp_warnings']:
                    st.warning(w)

        with st.form("dp_edit_form"):
            edited_dp_df = st.data_editor(
                st.session_state['dp_parsed_df'],
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Deadline": st.column_config.DateColumn("Deadline", format="DD.MM.YYYY"),
                    "WaybillReceived": st.column_config.SelectboxColumn("WaybillReceived", options=["No", "Yes"]),
                    "ActReceived": st.column_config.SelectboxColumn("ActReceived", options=["No", "Yes"]),
                }
            )
            tsv_date_option = st.selectbox(
                "Date format for SharePoint Lists (Excel & Clipboard Copy)",
                options=["MM/DD/YYYY (SharePoint US)", "DD.MM.YYYY (SharePoint UA)", "YYYY-MM-DD (ISO)"],
                index=0
            )
            export_dp_submitted = st.form_submit_button("✅ Prepare Excel & Grid View Copy", use_container_width=True)

        if export_dp_submitted:
            fmt_map = {
                "MM/DD/YYYY (SharePoint US)": ("%m/%d/%Y", "mm/dd/yyyy"),
                "DD.MM.YYYY (SharePoint UA)": ("%d.%m.%Y", "dd.mm.yyyy"),
                "YYYY-MM-DD (ISO)": ("%Y-%m-%d", "yyyy-mm-dd")
            }
            py_date_fmt, xl_date_fmt = fmt_map[tsv_date_option]
            clean_df = edited_dp_df.dropna(how="all").reset_index(drop=True)
            excel_buf = generate_dp_excel_in_memory(clean_df, excel_date_fmt=xl_date_fmt)
            tsv_str = generate_dp_tsv(clean_df, date_fmt=py_date_fmt)
            html_str = generate_dp_html_table(clean_df, date_fmt=py_date_fmt)

            st.session_state['dp_parsed_df'] = clean_df
            st.session_state['dp_excel_data'] = excel_buf.getvalue()
            st.session_state['dp_tsv_data'] = tsv_str
            st.session_state['dp_html_data'] = html_str
            st.session_state['dp_ready'] = True

    if st.session_state.get('dp_ready'):
        row_cnt = len(st.session_state['dp_parsed_df'])
        st.success(f"Готово до імпорту! Рядків: {row_cnt}.")
        st.markdown("### 3. Export to Microsoft Lists")
        st.download_button(
            label="📊 Download Excel for Lists / Power Automate (.xlsx)",
            data=st.session_state['dp_excel_data'],
            file_name=st.session_state.get('dp_filename', 'Lists_Import.xlsx'),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
        with st.expander("📋 Copy as Table for Microsoft Lists Grid View (Подання «Імпорт»)", expanded=True):
            st.caption("Копіює дані як HTML-таблицю (як у Excel) + чистий TSV без авто-екранування лапок. У Microsoft Lists: подання «Імпорт» → «Редагувати в поданні сітки» → клікніть по клітинці Order_Request → натисніть стрілку ← (щоб виділити PO_Number без входу в текст) → Ctrl+V.")
            render_dp_copy_table_button(
                st.session_state.get('dp_html_data', ''),
                st.session_state.get('dp_tsv_data', ''),
                row_cnt
            )
