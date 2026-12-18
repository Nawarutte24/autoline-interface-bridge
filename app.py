import streamlit as st
import pandas as pd
import openpyxl
import json
import os
import sys
import datetime
import re
from io import BytesIO
from collections import defaultdict
from src.dedup_manager import (
    ExportHistoryStore,
    compute_upload_signature,
    extract_invoice_records,
    generate_reconcile_excel,
    parse_previous_autoline_files,
    recompute_aftersales_stats_and_preview,
    recompute_sales_stats_and_preview,
    run_dedup_and_reconcile,
)

# =============================================================================
# 1. FIXED RULES & CONFIGURATION (DEALERPRO -> AUTOLINE)
# =============================================================================
AUTOMATED_CONFIG = {
    "doc_code": "ARI",
    "currency": "THB",
    "tax_group": "U",
    "tax_group_non_vat": "OS",
    "tax_code_non_vat": "O",
    "terms": 30,
    "subaccount_default": "X0004",
    "credit_reason_code": "00000004",  # Incorrect (Credit Reason for Autoline ARC)
    "ar_gl_code": "11311001",
    "ar_department": "0000",
    "parts_cogs_gl_code": "51211006",  # บัญชีต้นทุนขายอะไหล่ (COGS)
    "parts_cogs_tax_code": "O",        # Non-VAT (0%)
    "parts_cogs_aftstype": "R",
    "parts_cogs_partfran": "J",
    "parts_cogs_partprod": "A",
    "inventory_gl_code": "11511112",   # บัญชีสต็อกอะไหล่ (Inventory)
    "inventory_department": "0000",    # แผนกสต็อก (Control Account)
    "inventory_tax_code": "O",         # Non-VAT (0%) ป้องกันไม่ให้คิดภาษีซ้ำซ้อน
    "inventory_manufact": "JEEP",      # Fixed ค่าคงที่
    "inventory_model": "JEEP-G6",      # Fixed ค่าคงที่
    "parts": {
        "gl_code": "41211001",  # Part -> 41211001
        "department": "4002",   # งานอะไหล่: 4002
        "tax_code": "S",
        "aftstype": "R",
        "partfran": "J",
        "partprod": "A"
    },
    "labor": {
        "gl_code": "42111001",  # Labor -> 42111001
        "department": "5002",   # งานบริการ: 5002
        "tax_code": "S",
        "aftstype": "R",
        "servprod": "S",        # SERVPROD ปรับเป็น S
        "servicefranc": "JEEP"
    },
    "sublet": {
        "gl_code": "42111001",  # Sublet -> 42111001
        "department": "5002",   # งานบริการ: 5002
        "tax_code": "S",
        "aftstype": "R",
        "servprod": "S",        # SERVPROD ปรับเป็น S
        "servicefranc": "JEEP"
    }
}

def resolve_branch(h_row=None, invoice_number=None):
    """
    BRANCH Mapping Rule:
    - สาขา 02 (KSN / KasetNawamin หรือ invoice ขึ้นต้นด้วย '02') -> '0002'
    - สาขา 01, 03, 04, 05 หรืออื่นๆ -> '0001'
    """
    inv_str = ""
    if invoice_number:
        inv_str = str(invoice_number).strip()
    elif h_row is not None:
        inv_str = str(h_row.get("invoice_number", "")).strip()
        
    if inv_str.startswith("02"):
        return "0002"
    if inv_str.startswith(("01", "03", "04", "05")):
        return "0001"

    if h_row is not None:
        pfx = str(h_row.get("dealer_prefix", "")).strip().upper()
        b_name = str(h_row.get("branch_name", "")).strip().lower()
        if pfx == "KSN" or "kasetnawamin" in b_name or "02" in pfx:
            return "0002"
            
    return "0001"

def resolve_branch_by_invoice(invoice_number):
    return resolve_branch(invoice_number=invoice_number)

# -----------------------------------------------------------------------------
# UNIFIED CUSTOMER MASTER & ARCODE MAPPINGS (SALE & AFTERSALE)
# DealerPro Code = Autoline Code = Customer Name (3-Way Mapping)
# -----------------------------------------------------------------------------
UNIFIED_ARCODE_BY_DEALERPRO = {
    "1005": "A0005",  # ธนาคารไทยพาณิชย์ จำกัด (มหาชน)
    "1011": "A0011",  # บริษัท ลีสซิ่งกสิกรไทย จำกัด
    "1104": "A0107",  # ธนาคารทหารไทยธนชาต จำกัด (มหาชน)
    "1163": "A0168",  # บริษัท ไทยโอริกซ์ลีสซิ่ง จำกัด (สำนักงานใหญ่)
    "1333": "A0339",  # บริษัท ภัทรลิสซิ่ง จำกัด (มหาชน)
    "1391": "A0397",  # บริษัท เอ็มยูเอฟจี เอฟแอนด์แอล (ประเทศไทย) จำกัด
    "1152": "A0465",  # บริษัท อัลฟ่า เอกซ์ จำกัด (สำนักงานใหญ่)
    "1485": "K0001",  # ธนาคารกรุงศรีอยุธยา จำกัด (มหาชน)
    "1102": "T0006",  # ธนาคารทิสโก้ จำกัด(มหาชน)
    "3508": "K0009",  # บริษัท กรุงเทพแกรนด์แปซิฟิคลีส จำกัด (มหาชน) (สำนักงานใหญ่)
    "2449": "B0001",  # บริษัท บีเอ็มดับเบิลยู ลิสซึ่ง (ประเทศไทย) จำกัด ( สำนักงานใหญ่ )
    "2470": "X0005",  # บริษัท เอ็กซ์ โมบิลิตี้ พลัส จำกัด
    "1150": "A0155",  # บริษัท ทิพยประกันภัย จำกัด (มหาชน)
    "1193": "A0198",  # บริษัท กรุงเทพประกันภัย จำกัด (มหาชน)
    "1213": "A0218",  # บมจ.เอ็ม เอส ไอ จี ประกันภัย (ประเทศไทย)
    "1223": "A0228",  # บริษัท แอกซ่าประกันภัย จำกัด (มหาชน)
    "2835": "C0007",  # บริษัท ชับบ์สามัคคีประกันภัย จำกัด (มหาชน)
    "1456": "F0001",  # บริษัท ฟอลคอนประกันภัย จำกัด (มหาชน)
    "1491": "K0007",  # บริษัท กรุงไทยพานิชประกันภัย จำกัด(มหาชน)
    "1493": "L0001",  # บริษัท แอลเอ็มจี ประกันภัย จำกัด (มหาชน)
    "1509": "M0019",  # บริษัท เมืองไทยประกันภัย จำกัด (มหาชน)
    "1625": "A0025",  # บริษัท มาสเตอร์ คาร์เร้นเทิล เซอร์วิส จำกัด
    "2419": "A0025",  # บริษัท มาสเตอร์ คาร์เร้นเทิล จำกัด
    "1503": "A0025",  # มาสเตอร์ คาร์ เร้นเทิล จำกัด
    "1527": "X0005",  # บริษัท เอ็กซ์ โมบิลิตี้ พลัส จำกัด
    "1526": "X0006",  # บริษัท เอ็กซ์ โมบิลิตี้ (ประเทศไทย) จำกัด
    "2907": "M0012",  # MMS BOSCH สาขา ภูเก็ต
}

UNIFIED_CUSTOMER_ENTRIES = [
    ("A0005", "ธนาคารไทยพาณิชย์ จำกัด (มหาชน)", ["ไทยพาณิชย์", "scb"]),
    ("A0011", "บริษัท ลีสซิ่งกสิกรไทย จำกัด", ["ลีสซิ่งกสิกรไทย", "กสิกรไทย", "k-leasing", "k leasing"]),
    ("A0107", "ธนาคารทหารไทยธนชาต จำกัด (มหาชน)", ["ทหารไทยธนชาต", "ttb", "tmb"]),
    ("A0168", "บริษัท ไทยโอริกซ์ลีสซิ่ง จำกัด (สำนักงานใหญ่)", ["ไทยโอริกซ์", "orix"]),
    ("A0339", "บริษัท ภัทรลิสซิ่ง จำกัด (มหาชน)", ["ภัทรลิสซิ่ง", "ภัทร ลิสซิ่ง", "phatra leasing", "phatra"]),
    ("A0397", "บริษัท เอ็มยูเอฟจี เอฟแอนด์แอล (ประเทศไทย) จำกัด", ["เอ็มยูเอฟจี", "mufg"]),
    ("A0465", "บริษัท อัลฟ่า เอกซ์ จำกัด (สำนักงานใหญ่)", ["อัลฟ่า เอกซ์", "อัลฟ่าเอกซ์", "alpha x", "alpha-x"]),
    ("K0001", "ธนาคารกรุงศรีอยุธยา จำกัด (มหาชน)", ["กรุงศรีอยุธยา", "กรุงศรี", "krungsri", "bay"]),
    ("T0006", "ธนาคารทิสโก้ จำกัด(มหาชน)", ["ทิสโก้", "tisco"]),
    ("K0009", "บริษัท กรุงเทพแกรนด์แปซิฟิคลีส จำกัด (มหาชน) (สำนักงานใหญ่)", ["กรุงเทพแกรนด์แปซิฟิค", "แกรนด์แปซิฟิค", "bgpl"]),
    ("B0001", "บริษัท บีเอ็มดับเบิลยู ลิสซึ่ง (ประเทศไทย) จำกัด ( สำนักงานใหญ่ )", ["บีเอ็มดับเบิลยู", "bmw"]),
    ("X0005", "บริษัท เอ็กซ์ โมบิลิตี้ พลัส จำกัด", ["เอ็กซ์ โมบิลิตี้ พลัส", "เอ็กซ์โมบิลิตี้ พลัส", "x mobility plus"]),
    ("A0155", "บริษัท ทิพยประกันภัย จำกัด (มหาชน)", ["ทิพยประกันภัย", "ทิพย ประกันภัย", "dhipaya"]),
    ("A0198", "บริษัท กรุงเทพประกันภัย จำกัด (มหาชน)", ["กรุงเทพประกันภัย", "กรุงเทพ ประกันภัย", "bangkok insurance"]),
    ("A0218", "บมจ.เอ็ม เอส ไอ จี ประกันภัย (ประเทศไทย)", ["เอ็ม เอส ไอ จี", "เอ็มเอสไอจี", "msig"]),
    ("A0228", "บริษัท แอกซ่าประกันภัย จำกัด (มหาชน)", ["แอกซ่าประกันภัย", "แอกซ่า ประกันภัย", "axa"]),
    ("C0007", "บริษัท ชับบ์สามัคคีประกันภัย จำกัด (มหาชน)", ["ชับบ์สามัคคีประกันภัย", "ชับบ์สามัคคี", "ชับบ์", "chubb"]),
    ("F0001", "บริษัท ฟอลคอนประกันภัย จำกัด (มหาชน)", ["ฟอลคอนประกันภัย", "ฟอลคอน ประกันภัย", "falcon"]),
    ("K0007", "บริษัท กรุงไทยพานิชประกันภัย จำกัด(มหาชน)", ["กรุงไทยพานิชประกันภัย", "กรุงไทยพานิช", "กรุงไทยพาณิช", "kpi"]),
    ("L0001", "บริษัท แอลเอ็มจี ประกันภัย จำกัด (มหาชน)", ["แอลเอ็มจี ประกันภัย", "แอลเอ็มจีประกันภัย", "lmg"]),
    ("M0019", "บริษัท เมืองไทยประกันภัย จำกัด (มหาชน)", ["เมืองไทยประกันภัย", "เมืองไทย ประกันภัย", "muang thai insurance"]),
    ("M0012", "บริษัท มาสเตอร์ มอเตอร์ เซอร์วิสเซส (ประเทศไทย) จำกัด", ["มาสเตอร์ มอเตอร์ เซอร์วิสเซส", "มาสเตอร์ มอเตอร์", "master motor", "mms"]),
    ("A0025", "บริษัท มาสเตอร์ คาร์เร้นเทิล จำกัด", ["มาสเตอร์ คาร์เร้นเทิล", "มาสเตอร์ คาร์ เร้นเทิล", "มาสเตอร์ คาร์เร้นเทิล เซอร์วิส", "master car rental"]),
    ("X0006", "บริษัท เอ็กซ์ โมบิลิตี้ (ประเทศไทย) จำกัด", ["เอ็กซ์ โมบิลิตี้", "เอ็กซ์โมบิลิตี้", "x mobility"]),
]

def resolve_unified_arcode(dealerpro_code=None, customer_name=None, context="aftersale", default_override=None):
    """
    จับคู่ ARCODE 3 ทาง (DealerPro Code = Autoline Code = Customer Name):
    1. ตรวจสอบรหัสจาก DealerPro (ถ้ามีระบุ เช่น customer_code ใน Aftersales หรือ fin_coy ใน Sales)
    2. ตรวจสอบจากชื่อลูกค้า (Customer Name)
    3. ค่าเริ่มต้นตามบริบท (Context):
       - ฝั่ง Sale: ค่าเริ่มต้นเป็น 'X0003' (Vehicle Xpeng)
       - ฝั่ง Aftersale: ค่าเริ่มต้นเป็น 'X0004' (Service Xpeng)
    """
    # 1. Match from DealerPro code
    if dealerpro_code is not None:
        d_code = str(dealerpro_code).strip().split('.')[0]
        if d_code in UNIFIED_ARCODE_BY_DEALERPRO:
            return UNIFIED_ARCODE_BY_DEALERPRO[d_code]
            
    # 2. Match from Customer Name
    c = str(customer_name or "").strip().lower()
    if c and c != "nan" and c != "none":
        if "มัดจำอะไหล่" in c or ("มัดจำ" in c and "อะไหล่" in c) or "parts deposit" in c:
            return "D0001"
            
        if any(k in c for k in ["ซีเจ", "ทีจี", "ซูมิ", "มิซูโฮ"]):
            return "X0003"
            
        # Specific disambiguation rules:
        # X Mobility Plus (X0005) vs X Mobility Thailand (X0006)
        if ("เอ็กซ์" in c or "x mobility" in c) and ("พลัส" in c or "plus" in c):
            return "X0005"
        if "เอ็กซ์ โมบิลิตี้" in c or "เอ็กซ์โมบิลิตี้" in c or "x mobility" in c:
            return "X0006"
            
        # Master Car Rental (A0025) vs Master Motor Services (M0012)
        # A0025: บริษัท มาสเตอร์ คาร์เร้นเทิล จำกัด (Car Rental / รถเช่า - รวมชื่อที่มี 'คาร์เร้นเทิล เซอร์วิส')
        # M0012: บริษัท มาสเตอร์ มอเตอร์ เซอร์วิสเซส (ประเทศไทย) จำกัด (MMS / Motor Services / ศูนย์บริการ)
        c_compact = c.replace(" ", "")
        if "คาร์เร้นเทิล" in c_compact or "carrental" in c_compact or ("master" in c and "rental" in c) or ("มาสเตอร์" in c and "เร้นเทิล" in c):
            return "A0025"
        if "มาสเตอร์มอเตอร์" in c_compact or "mastermotor" in c_compact or "mms" in c or "mmsbosch" in c_compact or ("มาสเตอร์" in c and "มอเตอร์" in c):
            return "M0012"
                
        # Non-life Insurance vs Life Insurance
        if "ทิพย" in c and "ประกัน" in c:
            return "A0155"
        if "กรุงเทพ" in c and "ประกัน" in c and "ชีวิต" not in c:
            return "A0198"
        if "เมืองไทย" in c and "ประกัน" in c and "ชีวิต" not in c:
            return "M0019"
            
        for autoline_code, off_name, keywords in UNIFIED_CUSTOMER_ENTRIES:
            clean_off = off_name.replace("บริษัท", "").replace("จำกัด", "").replace("จํากัด", "").replace("(มหาชน)", "").replace("(สำนักงานใหญ่)", "").replace("( สำนักงานใหญ่ )", "").replace("ธนาคาร", "").strip().lower()
            if clean_off and clean_off in c:
                return autoline_code
            for kw in keywords:
                if kw.lower() in c:
                    return autoline_code
                    
    # 3. Fallback default by context
    if default_override is not None:
        return default_override
    if context == "sale":
        return "X0003"
    return "X0004"

def resolve_aftersales_subaccount(customer_name, dealerpro_code=None, default="X0004"):
    return resolve_unified_arcode(dealerpro_code=dealerpro_code, customer_name=customer_name, context="aftersale", default_override=default)

# =============================================================================
# 2. TEMPLATE GENERATOR
# =============================================================================
def get_base_autoline_workbook(template_path=None):
    if template_path and os.path.exists(template_path):
        try:
            return openpyxl.load_workbook(template_path)
        except Exception:
            pass
            
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    
    ws.cell(1, 1).value = "This template is for AR/AP documents using debit and credit value columns"
    ws.cell(1, 11).value = "Rows 1 to 6 must be copied to any new sheets. Data for import must start on line 7 of the sheet."
    
    h_headers = [
        "JNLDESC", "JNLCODE", "JNLPAGE", "JNLBATCH", "JNLITEM", "JNLDOCCODE",
        "CURRENCY", "DOCSEQ", "TOTALTAX", "TOTALVALUE", "DOCDATE", "DOCNUM",
        "ITEMREFERENCE", "MISCREFERENCE", "DELIVEREDDATE", "SUBACCOUNT", "CONTACT",
        "SUBACNAME", "SUBACPOSTCODE", "SUBACTAXNO", "TAXGROUP", "SETTTERMS",
        "TERMS", "SRCBRANCH", "CRCODE"
    ]
    for idx, h in enumerate(h_headers, 1):
        ws.cell(3, idx).value = h
        
    i_headers = [
        "", "JNLCODE", "JNLPAGE", "JNLBATCH", "JNLITEM", "JNLDOCCODE", "CURRENCY",
        "JNLLINE", "BRANCH", "DEPARTMENT", "GLCODE", "SUFFIX", "DEBIT", "CREDIT",
        "NARRATIVE", "QUANTITY", "TAXCODE", "DISCOUNTLINE", "ADVICENOTE", "ORDERNUMBER",
        "MANUFACT", "MODEL", "SALETYPE", "AFTSTYPE", "PRODGROUP", "PARTFRAN",
        "SERVPROD", "PARTPROD", "SERVICEFRANC", "LA10"
    ]
    for idx, h in enumerate(i_headers, 1):
        if h:
            ws.cell(5, idx).value = h
            
    return wb

# =============================================================================
# 3. PROCESSING & TRANSFORMATION ENGINE
# =============================================================================
def read_input_file(file_obj):
    """
    Smart File Reader:
    - รองรับทั้งไฟล์ Excel (.xlsx, .xls) และ CSV (.csv)
    - ตรวจจับและรองรับการเข้ารหัสภาษาไทยอัตโนมัติ (utf-8-sig, utf-8, cp874, tis-620)
    - กำหนด dtype=str สำหรับ CSV เพื่อรักษาเลข 0 ด้านหน้า (เช่น รหัสสาขา '009', '02')
    """
    file_name = getattr(file_obj, "name", "")
    if isinstance(file_obj, str):
        file_name = file_obj
        
    is_csv = file_name.lower().endswith(".csv")
    
    if is_csv:
        encodings = ["utf-8-sig", "utf-8", "cp874", "tis-620"]
        for enc in encodings:
            try:
                if hasattr(file_obj, "seek"):
                    file_obj.seek(0)
                return pd.read_csv(file_obj, encoding=enc, dtype=str)
            except Exception:
                continue
        if hasattr(file_obj, "seek"):
            file_obj.seek(0)
        return pd.read_csv(file_obj, dtype=str)
    else:
        try:
            if hasattr(file_obj, "seek"):
                file_obj.seek(0)
            return pd.read_excel(file_obj)
        except Exception:
            # Fallback กรณีไฟล์ CSV แต่เปลี่ยนนามสกุล หรือไม่มีนามสกุล
            for enc in ["utf-8-sig", "utf-8", "cp874", "tis-620"]:
                try:
                    if hasattr(file_obj, "seek"):
                        file_obj.seek(0)
                    return pd.read_csv(file_obj, encoding=enc, dtype=str)
                except Exception:
                    continue
            raise

def load_and_validate_inputs(header_file, detail_file):
    df_header = read_input_file(header_file)
    df_detail = read_input_file(detail_file)
        
    df_header.columns = [str(c).strip() for c in df_header.columns]
    df_detail.columns = [str(c).strip() for c in df_detail.columns]
    
    if "invoice_number" not in df_header.columns:
        raise ValueError("ไฟล์ Header ไม่มีคอลัมน์ 'invoice_number'")
    if "invoice_number" not in df_detail.columns:
        raise ValueError("ไฟล์ Detail ไม่มีคอลัมน์ 'invoice_number'")
        
    # กรองแถวว่าง / แถวสรุปผลรวมท้ายไฟล์ที่ไม่มีเลขที่ใบแจ้งหนี้
    df_header = df_header[df_header["invoice_number"].notna()].copy()
    df_detail = df_detail[df_detail["invoice_number"].notna()].copy()
    
    df_header["invoice_number"] = df_header["invoice_number"].astype(str).str.strip()
    df_detail["invoice_number"] = df_detail["invoice_number"].astype(str).str.strip()
    
    df_header = df_header[~df_header["invoice_number"].str.lower().isin(["", "nan", "none"])].copy()
    df_detail = df_detail[~df_detail["invoice_number"].str.lower().isin(["", "nan", "none"])].copy()
    
    # ไม่นำเข้าบิลที่ขึ้นต้นด้วย CA หรือ HA
    excluded_prefixes = ("CA", "HA")
    df_header = df_header[~df_header["invoice_number"].str.upper().str.startswith(excluded_prefixes)].copy()
    df_detail = df_detail[~df_detail["invoice_number"].str.upper().str.startswith(excluded_prefixes)].copy()
    
    if "Preview_Document" in df_header.columns:
        df_header["Preview_Document"] = df_header["Preview_Document"].fillna("").astype(str).str.strip()
        df_header.loc[df_header["Preview_Document"].str.lower() == "nan", "Preview_Document"] = ""
    else:
        df_header["Preview_Document"] = ""
        
    if "transaction_type" in df_header.columns:
        df_header["transaction_type"] = df_header["transaction_type"].fillna("").astype(str).str.strip().str.upper()
    else:
        df_header["transaction_type"] = ""
        
    for c in ["customer_name", "repair_order_number"]:
        if c in df_header.columns:
            df_header[c] = df_header[c].fillna("").astype(str).str.strip()
            df_header.loc[df_header[c].str.lower() == "nan", c] = ""
            
    df_detail["category"] = df_detail["category"].fillna("").astype(str).str.strip().str.upper()
    
    for col in ["sales", "sales_tax", "nett_price", "discount_amount", "cost_of_sales"]:
        if col in df_detail.columns:
            df_detail[col] = pd.to_numeric(df_detail[col], errors="coerce").fillna(0.0)
            
    for col in ["sales", "sales_tax", "total", "labor_amount", "parts_amount", "other_amount", "nett_price", "cost_of_sales"]:
        if col in df_header.columns:
            df_header[col] = pd.to_numeric(df_header[col], errors="coerce").fillna(0.0)
            
    if "invoice_create_date" in df_header.columns:
        df_header["parsed_date"] = pd.to_datetime(df_header["invoice_create_date"], errors="coerce")
    else:
        df_header["parsed_date"] = pd.Timestamp.now()
        
    return df_header, df_detail

def transform_to_autoline_data(df_header, df_detail):
    rows_to_write = []
    preview_records = []
    
    batch_idx = 1
    total_debit_sum = 0.0
    total_credit_sum = 0.0
    
    inv_revenue = 0.0
    inv_tax = 0.0
    inv_ar = 0.0
    
    cn_revenue = 0.0
    cn_tax = 0.0
    cn_ar = 0.0
    
    total_parts_cogs = 0.0
    
    count_inv = 0
    count_cn = 0
    unbalanced_docs = []
    
    detail_by_inv = {inv: grp for inv, grp in df_detail.groupby("invoice_number")}
        
    for _, h_row in df_header.iterrows():
        inv_no = str(h_row["invoice_number"]).strip()
        if not inv_no or inv_no.lower() in ("nan", "none") or inv_no.upper().startswith(("CA", "HA")):
            continue
            
        doc_date = h_row.get("parsed_date")
        if pd.isna(doc_date) or not isinstance(doc_date, (datetime.datetime, pd.Timestamp)):
            doc_date = datetime.datetime.now()
        else:
            doc_date = doc_date.to_pydatetime() if isinstance(doc_date, pd.Timestamp) else doc_date
            
        trans_type = str(h_row.get("transaction_type", "")).strip().upper()
        h_nett = float(h_row.get("nett_price", 0.0))
        h_tax = float(h_row.get("sales_tax", 0.0))
        h_total = float(h_row.get("total", 0.0))
        prev_doc = str(h_row.get("Preview_Document", "")).strip() if pd.notna(h_row.get("Preview_Document")) else ""
        if prev_doc.lower() == "nan":
            prev_doc = ""
            
        # ตรวจสอบว่าเป็นใบลดหนี้ (Credit Note - CN) หรือไม่
        is_cn = (trans_type == "C") or (h_total < 0)
        
        doc_code = "ARC" if is_cn else "ARI"
        doc_seq = "SCREDITV" if is_cn else "SINVOICV"
        
        doc_nett = round(abs(h_nett), 2)
        doc_tax = round(abs(h_tax), 2)
        doc_total = round(abs(h_total), 2)
        
        # ตรวจสอบว่าเอกสารมีภาษีมูลค่าเพิ่มหรือไม่
        # หากไม่มี VAT: TAXGROUP เป็น OS และ TAXCODE เป็น O
        has_vat = (doc_tax > 0)
        tax_group_val = AUTOMATED_CONFIG["tax_group"] if has_vat else AUTOMATED_CONFIG.get("tax_group_non_vat", "OS")
        crcode_val = AUTOMATED_CONFIG.get("credit_reason_code", "00000004") if is_cn else None
        
        cust_name = str(h_row.get("customer_name", "")).strip() if pd.notna(h_row.get("customer_name")) else ""
        if cust_name.lower() == "nan":
            cust_name = ""
        ro_no = str(h_row.get("repair_order_number", "")).strip() if pd.notna(h_row.get("repair_order_number")) else ""
        if ro_no.lower() == "nan":
            ro_no = ""
        
        # Col N: MISCREFERENCE
        # สำหรับ CN: รวม prev_doc ด้วย -> f"{inv_no}_{prev_doc}_{cust_name}_{ro_no}"
        # สำหรับ Invoice ปกติ: f"{inv_no}_{cust_name}_{ro_no}"
        if is_cn and prev_doc:
            parts = [inv_no, prev_doc, cust_name, ro_no]
        else:
            parts = [inv_no, cust_name, ro_no]
        misc_ref = "_".join([p for p in parts if p])
        narrative = misc_ref
        
        cust_code = str(h_row.get("customer_code", "")).strip()
        subaccount = resolve_aftersales_subaccount(customer_name=cust_name, dealerpro_code=cust_code, default=AUTOMATED_CONFIG.get("subaccount_default", "X0004"))
        terms_val = AUTOMATED_CONFIG["terms"]
        src_branch = resolve_branch(h_row=h_row, invoice_number=inv_no)
        
        # Detail lookup: สำหรับ CN ให้อ้างอิง Preview_Document ใน Detail ก่อน
        lookup_inv = prev_doc if (is_cn and prev_doc and prev_doc in detail_by_inv) else inv_no
        d_group = detail_by_inv.get(lookup_inv, pd.DataFrame())
        
        cat_sales = {}
        if not d_group.empty:
            cat_sales_raw = {}
            cat_disc_raw = {}
            cat_nett_raw = {}
            cat_tax_raw = {}

            has_lfr20sc = False
            for _, d_row in d_group.iterrows():
                p_code = str(d_row.get("product_code", "")).strip().upper()
                if p_code == "LFR20SC":
                    has_lfr20sc = True
                c_raw = str(d_row.get("category", "")).strip().upper()
                if c_raw in ["P", "L", "S", "C"]:
                    c = "S" if c_raw == "C" else c_raw
                    s_val = abs(float(d_row.get("sales", 0.0) or 0.0))
                    disc_val = abs(float(d_row.get("discount_amount", 0.0) or 0.0))
                    nett_val = abs(float(d_row.get("nett_price", 0.0) or 0.0))
                    tax_val = abs(float(d_row.get("sales_tax", 0.0) or 0.0))
                    
                    cat_sales_raw[c] = cat_sales_raw.get(c, 0.0) + s_val
                    cat_disc_raw[c] = cat_disc_raw.get(c, 0.0) + disc_val
                    cat_nett_raw[c] = cat_nett_raw.get(c, 0.0) + nett_val
                    cat_tax_raw[c] = cat_tax_raw.get(c, 0.0) + tax_val

            # Special Rule: LFR20SC campaign discount 350 THB is dedicated 100% to Labor
            if has_lfr20sc:
                cat_disc_raw["L"] = cat_disc_raw.get("L", 0.0) + 350.0
                cat_nett_raw["L"] = max(0.0, cat_nett_raw.get("L", 0.0) - 350.0)

            active_cats = [c for c in ["P", "L", "S"] if cat_sales_raw.get(c, 0.0) > 0 or cat_nett_raw.get(c, 0.0) > 0]
            disc_cats = [c for c in active_cats if abs(cat_disc_raw.get(c, 0.0)) > 0.001]
            non_disc_cats = [c for c in active_cats if abs(cat_disc_raw.get(c, 0.0)) <= 0.001]

            if len(active_cats) == 1:
                cat_sales[active_cats[0]] = doc_nett
            elif len(disc_cats) > 0 and len(non_disc_cats) > 0:
                # Category-Specific Discount Attribution: Non-discounted categories get full sales price
                sum_non_disc = sum(round(cat_sales_raw[c], 2) for c in non_disc_cats)
                rem_net = round(doc_nett - sum_non_disc, 2)
                if rem_net >= 0:
                    for c in non_disc_cats:
                        cat_sales[c] = round(cat_sales_raw[c], 2)
                    if len(disc_cats) == 1:
                        cat_sales[disc_cats[0]] = rem_net
                    else:
                        tot_disc_nett = sum(cat_nett_raw[c] for c in disc_cats)
                        if tot_disc_nett > 0:
                            alloc = 0.0
                            for c in disc_cats[:-1]:
                                c_amt = round(rem_net * (cat_nett_raw[c] / tot_disc_nett), 2)
                                cat_sales[c] = c_amt
                                alloc += c_amt
                            cat_sales[disc_cats[-1]] = round(rem_net - alloc, 2)
                        else:
                            cat_sales[disc_cats[0]] = rem_net
                else:
                    tot_nett = sum(cat_nett_raw[c] for c in active_cats)
                    if tot_nett > 0:
                        alloc = 0.0
                        for c in active_cats[:-1]:
                            c_amt = round(doc_nett * (cat_nett_raw[c] / tot_nett), 2)
                            cat_sales[c] = c_amt
                            alloc += c_amt
                        cat_sales[active_cats[-1]] = round(doc_nett - alloc, 2)
                    else:
                        cat_sales[active_cats[0]] = doc_nett
            elif len(disc_cats) == len(active_cats):
                # All categories have discount: allocate proportionally by nett_price
                tot_nett = sum(cat_nett_raw[c] for c in active_cats)
                if tot_nett > 0:
                    alloc = 0.0
                    for c in active_cats[:-1]:
                        c_amt = round(doc_nett * (cat_nett_raw[c] / tot_nett), 2)
                        cat_sales[c] = c_amt
                        alloc += c_amt
                    cat_sales[active_cats[-1]] = round(doc_nett - alloc, 2)
                else:
                    cat_sales[active_cats[0]] = doc_nett
            else:
                # No category has discount: allocate proportionally by sales
                tot_s = sum(cat_sales_raw[c] for c in active_cats)
                if tot_s > 0:
                    alloc = 0.0
                    for c in active_cats[:-1]:
                        c_amt = round(doc_nett * (cat_sales_raw[c] / tot_s), 2)
                        cat_sales[c] = c_amt
                        alloc += c_amt
                    cat_sales[active_cats[-1]] = round(doc_nett - alloc, 2)
                else:
                    cat_sales[active_cats[0]] = doc_nett
                    
        # Fallback to Header parts_amount / labor_amount / other_amount
        if not cat_sales:
            p_amt = abs(float(h_row.get("parts_amount", 0.0)))
            l_amt = abs(float(h_row.get("labor_amount", 0.0)))
            s_amt = abs(float(h_row.get("other_amount", 0.0)))
            tot_pl = p_amt + l_amt + s_amt
            if tot_pl > 0:
                sub_cats = []
                if p_amt > 0: sub_cats.append(("P", p_amt))
                if l_amt > 0: sub_cats.append(("L", l_amt))
                if s_amt > 0: sub_cats.append(("S", s_amt))
                if len(sub_cats) == 1:
                    cat_sales[sub_cats[0][0]] = doc_nett
                else:
                    allocated = 0.0
                    for c_name, c_val in sub_cats[:-1]:
                        c_amt = round(doc_nett * (c_val / tot_pl), 2)
                        cat_sales[c_name] = c_amt
                        allocated += c_amt
                    cat_sales[sub_cats[-1][0]] = round(doc_nett - allocated, 2)
            else:
                cat_sales["P"] = doc_nett
            
        # ตรวจสอบความสมดุลของเอกสารแต่ละใบ (Doc Total == Items + Tax)
        sum_items = round(sum(cat_sales.values()), 2)
        if abs(doc_total - (sum_items + doc_tax)) > 0.05:
            unbalanced_docs.append((inv_no, doc_total, sum_items, doc_tax))
            
        if is_cn:
            count_cn += 1
            cn_revenue += sum_items
            cn_tax += doc_tax
            cn_ar += doc_total
        else:
            count_inv += 1
            inv_revenue += sum_items
            inv_tax += doc_tax
            inv_ar += doc_total
            
        # 1. Header Row
        # Col A JNLDESC ใช้เลขที่เอกสาร (inv_no)
        header_record = {
            "type": "HEADER",
            "A": inv_no,
            "B": inv_no,
            "C": 1,
            "D": batch_idx,
            "E": None,
            "F": doc_code,
            "G": AUTOMATED_CONFIG["currency"],
            "H": doc_seq,
            "I": doc_tax,
            "J": doc_total,
            "K": doc_date,
            "L": None,
            "M": inv_no,
            "N": misc_ref,
            "O": doc_date,
            "P": subaccount,
            "Q": None,
            "R": None,
            "S": None,
            "T": None,
            "U": tax_group_val,
            "V": None,
            "W": terms_val,
            "X": src_branch,
            "Y": crcode_val
        }
        rows_to_write.append(header_record)
        preview_records.append({
            "Invoice": inv_no,
            "Row Type": f"HEADER ({doc_code})",
            "Batch": batch_idx,
            "Line": "",
            "Doc Code": doc_code,
            "Doc Seq": doc_seq,
            "Date": doc_date.strftime("%Y-%m-%d"),
            "GL Code": "",
            "Department": "",
            "Debit": "",
            "Credit": "",
            "Tax": doc_tax,
            "Total Value": doc_total,
            "Narrative": misc_ref,
            "Branch": src_branch,
            "Subaccount": subaccount
        })
        
        # 2. Blank Row
        rows_to_write.append({"type": "BLANK"})
        
        # 3. Line 1: AR Control Account
        # Normal Invoice -> DEBIT (ลูกหนี้เพิ่ม)
        # Credit Note (CN) -> CREDIT (ลูกหนี้ลด)
        ar_gl = AUTOMATED_CONFIG["ar_gl_code"]
        ar_dept = AUTOMATED_CONFIG["ar_department"]
        
        ar_debit = None if is_cn else doc_total
        ar_credit = doc_total if is_cn else None
        
        ar_record = {
            "type": "ITEM",
            "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
            "G": AUTOMATED_CONFIG["currency"], "H": 1,
            "I": src_branch, "J": ar_dept, "K": int(ar_gl), "L": None,
            "M": ar_debit, "N": ar_credit, "O": narrative, "P": None, "Q": None,
            "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
            "X": None, "Y": None, "Z": None, "AA": None, "AB": None, "AC": None, "AD": None
        }
        rows_to_write.append(ar_record)
        if ar_debit is not None:
            total_debit_sum += ar_debit
        if ar_credit is not None:
            total_credit_sum += ar_credit
            
        preview_records.append({
            "Invoice": inv_no,
            "Row Type": "CREDIT (AR)" if is_cn else "DEBIT (AR)",
            "Batch": batch_idx,
            "Line": 1,
            "Doc Code": "",
            "Doc Seq": "",
            "Date": doc_date.strftime("%Y-%m-%d"),
            "GL Code": ar_gl,
            "Department": ar_dept,
            "Debit": ar_debit if ar_debit is not None else "",
            "Credit": ar_credit if ar_credit is not None else "",
            "Tax": "",
            "Total Value": "",
            "Narrative": narrative,
            "Branch": src_branch,
            "Subaccount": subaccount
        })
        
        # 4. Line 2+: Revenue Lines
        # Normal Invoice -> CREDIT (รายได้เพิ่ม)
        # Credit Note (CN) -> DEBIT (รายได้ลด)
        line_num = 2
        for cat, amount in cat_sales.items():
            if amount <= 0:
                continue
                
            if cat == "P":
                cfg = AUTOMATED_CONFIG["parts"]
                gl_code_val = int(cfg["gl_code"])      # 41211001
                dept_val = str(cfg["department"])      # 4002 (งานอะไหล่)
                tax_code_val = cfg["tax_code"] if has_vat else AUTOMATED_CONFIG.get("tax_code_non_vat", "O")
                aftstype_val = cfg["aftstype"]
                partfran = cfg["partfran"]
                partprod = cfg["partprod"]
                servprod = None
                servicefranc = None
            elif cat == "L":
                cfg = AUTOMATED_CONFIG["labor"]
                gl_code_val = int(cfg["gl_code"])      # 42111001
                dept_val = str(cfg["department"])      # 5002 (งานบริการ)
                tax_code_val = cfg["tax_code"] if has_vat else AUTOMATED_CONFIG.get("tax_code_non_vat", "O")
                aftstype_val = cfg["aftstype"]
                partfran = None
                partprod = None
                servprod = cfg["servprod"]             # S
                servicefranc = cfg["servicefranc"]
            else: # S (Sublet)
                cfg = AUTOMATED_CONFIG["sublet"]
                gl_code_val = int(cfg["gl_code"])      # 42111001
                dept_val = str(cfg["department"])      # 5002 (งานบริการ)
                tax_code_val = cfg["tax_code"] if has_vat else AUTOMATED_CONFIG.get("tax_code_non_vat", "O")
                aftstype_val = cfg["aftstype"]
                partfran = None
                partprod = None
                servprod = cfg["servprod"]             # S
                servicefranc = cfg["servicefranc"]
            
            rev_debit = amount if is_cn else None
            rev_credit = None if is_cn else amount
            
            rev_record = {
                "type": "ITEM",
                "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
                "G": AUTOMATED_CONFIG["currency"], "H": line_num,
                "I": src_branch, "J": dept_val, "K": gl_code_val, "L": None,
                "M": rev_debit, "N": rev_credit, "O": narrative, "P": None, "Q": tax_code_val,
                "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
                "X": aftstype_val, "Y": None, "Z": partfran, "AA": servprod, "AB": partprod, "AC": servicefranc, "AD": None
            }
            rows_to_write.append(rev_record)
            if rev_debit is not None:
                total_debit_sum += rev_debit
            if rev_credit is not None:
                total_credit_sum += rev_credit
            
            preview_records.append({
                "Invoice": inv_no,
                "Row Type": f"DEBIT ({cat})" if is_cn else f"CREDIT ({cat})",
                "Batch": batch_idx,
                "Line": line_num,
                "Doc Code": "",
                "Doc Seq": "",
                "Date": doc_date.strftime("%Y-%m-%d"),
                "GL Code": str(gl_code_val),
                "Department": dept_val,
                "Debit": rev_debit if rev_debit is not None else "",
                "Credit": rev_credit if rev_credit is not None else "",
                "Tax": tax_code_val,
                "Total Value": "",
                "Narrative": narrative,
                "Branch": src_branch,
                "Subaccount": ""
            })
            line_num += 1
            
        # 5. Line COGS & Inventory (สร้างคู่ขนานเมื่อมีการขายอะไหล่และมีต้นทุน parts_cost > 0)
        parts_cost = 0.0
        if not d_group.empty and "cost_of_sales" in d_group.columns:
            parts_cost = float(d_group[d_group["category"] == "P"]["cost_of_sales"].sum())
        if parts_cost == 0.0 and cat_sales.get("P", 0.0) > 0:
            parts_cost = float(h_row.get("cost_of_sales", 0.0))
        parts_cost = round(abs(parts_cost), 2)
        
        if parts_cost > 0:
            total_parts_cogs += parts_cost
            cogs_gl = int(AUTOMATED_CONFIG.get("parts_cogs_gl_code", "51211006"))
            cogs_dept = AUTOMATED_CONFIG["parts"]["department"]
            cogs_tax = AUTOMATED_CONFIG.get("parts_cogs_tax_code", "O")
            cogs_afts = AUTOMATED_CONFIG.get("parts_cogs_aftstype", "R")
            cogs_fran = AUTOMATED_CONFIG.get("parts_cogs_partfran", "J")
            cogs_prod = AUTOMATED_CONFIG.get("parts_cogs_partprod", "A")
            
            # Normal Invoice (ARI): DEBIT COGS, CREDIT Stock
            # Credit Note (ARC): CREDIT COGS, DEBIT Stock
            cogs_debit = parts_cost if not is_cn else None
            cogs_credit = None if not is_cn else parts_cost
            
            cogs_record = {
                "type": "ITEM",
                "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
                "G": AUTOMATED_CONFIG["currency"], "H": line_num,
                "I": src_branch, "J": cogs_dept, "K": cogs_gl, "L": None,
                "M": cogs_debit, "N": cogs_credit, "O": narrative, "P": None, "Q": cogs_tax,
                "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
                "X": cogs_afts, "Y": None, "Z": cogs_fran, "AA": None, "AB": cogs_prod, "AC": None, "AD": None
            }
            rows_to_write.append(cogs_record)
            if cogs_debit is not None:
                total_debit_sum += cogs_debit
            if cogs_credit is not None:
                total_credit_sum += cogs_credit
                
            preview_records.append({
                "Invoice": inv_no,
                "Row Type": "CREDIT (COGS)" if is_cn else "DEBIT (COGS)",
                "Batch": batch_idx,
                "Line": line_num,
                "Doc Code": "",
                "Doc Seq": "",
                "Date": doc_date.strftime("%Y-%m-%d"),
                "GL Code": str(cogs_gl),
                "Department": cogs_dept,
                "Debit": cogs_debit if cogs_debit is not None else "",
                "Credit": cogs_credit if cogs_credit is not None else "",
                "Tax": cogs_tax,
                "Total Value": "",
                "Narrative": narrative,
                "Branch": src_branch,
                "Subaccount": ""
            })
            line_num += 1
            
            # Line Stock / Inventory
            inv_gl = int(AUTOMATED_CONFIG.get("inventory_gl_code", "11511112"))
            inv_dept = AUTOMATED_CONFIG.get("inventory_department", "0000")
            stock_tax_code = AUTOMATED_CONFIG.get("inventory_tax_code", "O")
            stock_mfg = AUTOMATED_CONFIG.get("inventory_manufact", "JEEP")
            stock_model = AUTOMATED_CONFIG.get("inventory_model", "JEEP-G6")
            
            stock_debit = parts_cost if is_cn else None
            stock_credit = None if is_cn else parts_cost
            
            stock_record = {
                "type": "ITEM",
                "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
                "G": AUTOMATED_CONFIG["currency"], "H": line_num,
                "I": src_branch, "J": inv_dept, "K": inv_gl, "L": None,
                "M": stock_debit, "N": stock_credit, "O": narrative, "P": None, "Q": stock_tax_code,
                "R": None, "S": None, "T": None, "U": stock_mfg, "V": stock_model, "W": None,
                "X": None, "Y": None, "Z": None, "AA": None, "AB": None, "AC": None, "AD": None
            }
            rows_to_write.append(stock_record)
            if stock_debit is not None:
                total_debit_sum += stock_debit
            if stock_credit is not None:
                total_credit_sum += stock_credit
                
            preview_records.append({
                "Invoice": inv_no,
                "Row Type": "DEBIT (Stock)" if is_cn else "CREDIT (Stock)",
                "Batch": batch_idx,
                "Line": line_num,
                "Doc Code": "",
                "Doc Seq": "",
                "Date": doc_date.strftime("%Y-%m-%d"),
                "GL Code": str(inv_gl),
                "Department": inv_dept,
                "Debit": stock_debit if stock_debit is not None else "",
                "Credit": stock_credit if stock_credit is not None else "",
                "Tax": stock_tax_code,
                "Total Value": "",
                "Narrative": narrative,
                "Branch": src_branch,
                "Subaccount": ""
            })
            line_num += 1
            
        batch_idx += 1
        # 6. เว้น 1 บรรทัดว่างหลังจบแต่ละบิล ก่อนขึ้นบิลถัดไป
        rows_to_write.append({"type": "BLANK"})
        
    # ลบแถวว่างส่วนเกินท้ายสุดหลังบิลสุดท้าย (ถ้ามี)
    if rows_to_write and rows_to_write[-1].get("type") == "BLANK":
        rows_to_write.pop()
        
    net_revenue = round(inv_revenue - cn_revenue, 2)
    net_tax = round(inv_tax - cn_tax, 2)
    net_ar = round(inv_ar - cn_ar, 2)
    
    summary_stats = {
        "total_documents": len(df_header),
        "count_inv": count_inv,
        "count_cn": count_cn,
        "total_debit": round(total_debit_sum, 2),
        "total_credit": round(total_credit_sum, 2),
        "total_parts_cogs": round(total_parts_cogs, 2),
        "net_revenue": net_revenue,
        "net_tax": net_tax,
        "net_ar": net_ar,
        "inv_revenue": round(inv_revenue, 2),
        "inv_tax": round(inv_tax, 2),
        "inv_ar": round(inv_ar, 2),
        "cn_revenue": round(cn_revenue, 2),
        "cn_tax": round(cn_tax, 2),
        "cn_ar": round(cn_ar, 2),
        "is_balanced": len(unbalanced_docs) == 0,
        "unbalanced_count": len(unbalanced_docs),
        "difference": round(abs((total_debit_sum - total_credit_sum) - (inv_tax - cn_tax)), 2)
    }
    
    summary_stats["by_branch"] = split_rows_by_branch(rows_to_write)
    preview_df = pd.DataFrame(preview_records)
    return rows_to_write, summary_stats, preview_df

def split_rows_by_branch(rows_to_write):
    """
    แยกรายการแถว Autoline ตามรหัสสาขา Autoline (Col X ของ HEADER หรือ Col I ของ ITEM):
    - Branch 0001: สาขา 01, 03, 04, 05
    - Branch 0002: สาขา 02
    พร้อมรันเลข Batch Number (Col D) ใหม่ตั้งแต่ 1..N สำหรับแต่ละไฟล์สาขา
    """
    doc_blocks = []
    current_block = []
    current_branch = "0001"
    
    for row in rows_to_write:
        if row.get("type") == "HEADER":
            if current_block:
                doc_blocks.append((current_branch, current_block))
                current_block = []
            current_branch = str(row.get("X", "0001")).strip()
            current_block.append(row)
        elif current_block:
            current_block.append(row)
            
    if current_block:
        doc_blocks.append((current_branch, current_block))
        
    branch_0001_rows = []
    branch_0002_rows = []
    b1_idx = 1
    b2_idx = 1
    
    for branch, block in doc_blocks:
        is_b1 = (branch != "0002")
        target_list = branch_0001_rows if is_b1 else branch_0002_rows
        target_idx = b1_idx if is_b1 else b2_idx
        
        for r in block:
            r_copy = dict(r)
            if r_copy.get("type") in ("HEADER", "ITEM"):
                r_copy["D"] = target_idx
            target_list.append(r_copy)
            
        if is_b1:
            b1_idx += 1
        else:
            b2_idx += 1
            
    if branch_0001_rows and branch_0001_rows[-1].get("type") == "BLANK":
        branch_0001_rows.pop()
    if branch_0002_rows and branch_0002_rows[-1].get("type") == "BLANK":
        branch_0002_rows.pop()
        
    return {
        "0001": {
            "branch": "0001",
            "rows": branch_0001_rows,
            "total_documents": b1_idx - 1
        },
        "0002": {
            "branch": "0002",
            "rows": branch_0002_rows,
            "total_documents": b2_idx - 1
        }
    }

def split_rows_by_dealerpro_branch(rows_to_write):
    """
    แยกรายการแถว Autoline ตามรหัสสาขา DealerPro ทั้ง 5 สาขา โดยอ้างอิงจาก 2 ตัวแรกของเลข Invoice:
    - 01: สาขา 01 (เช่น 01SI..., 01WG..., 01D...)
    - 02: สาขา 02 (เช่น 02SI..., 02WG..., 02D...)
    - 03: สาขา 03 (เช่น 03SI..., 03WG..., 03D...)
    - 04: สาขา 04 (เช่น 04SI..., 04WG..., 04D...)
    - 05: สาขา 05 (เช่น 05SI..., 05WG..., 05D...)
    พร้อมรันเลข Batch Number (Col D) ใหม่ตั้งแต่ 1..N สำหรับแต่ละไฟล์สาขา
    """
    doc_blocks = []
    current_block = []
    current_dp_branch = "01"
    
    for row in rows_to_write:
        if row.get("type") == "HEADER":
            if current_block:
                doc_blocks.append((current_dp_branch, current_block))
                current_block = []
            inv_no = str(row.get("A") or row.get("B") or "").strip()
            pfx = inv_no[:2]
            current_dp_branch = pfx if pfx in ("01", "02", "03", "04", "05") else (pfx if pfx else "01")
            current_block.append(row)
        elif current_block:
            current_block.append(row)
            
    if current_block:
        doc_blocks.append((current_dp_branch, current_block))
        
    branch_rows = defaultdict(list)
    branch_counters = defaultdict(int)
    
    for b_pfx, block in doc_blocks:
        branch_counters[b_pfx] += 1
        b_idx = branch_counters[b_pfx]
        
        for r in block:
            r_copy = dict(r)
            if r_copy.get("type") in ("HEADER", "ITEM", "DETAIL"):
                r_copy["D"] = b_idx
            branch_rows[b_pfx].append(r_copy)
            
    # Clean trailing BLANK
    for b_pfx in branch_rows:
        if branch_rows[b_pfx] and branch_rows[b_pfx][-1].get("type") == "BLANK":
            branch_rows[b_pfx].pop()
            
    result = {}
    for b_pfx in sorted(branch_rows.keys()):
        result[b_pfx] = {
            "branch": b_pfx,
            "rows": branch_rows[b_pfx],
            "total_documents": branch_counters[b_pfx]
        }
    return result

def generate_output_excel(template_path, rows_to_write):
    wb = get_base_autoline_workbook(template_path)
    ws = wb.active
    
    if ws.max_row >= 7:
        ws.delete_rows(7, ws.max_row - 6 + 10)
        
    current_row = 7
    for rec in rows_to_write:
        rec_type = rec.get("type")
        if rec_type == "BLANK":
            current_row += 1
            continue
            
        for col_letter, val in rec.items():
            if col_letter == "type":
                continue
            if val is not None:
                col_idx = openpyxl.utils.column_index_from_string(col_letter)
                cell = ws.cell(row=current_row, column=col_idx)
                cell.value = val
                
                if hasattr(val, "strftime"):
                    cell.number_format = "d/m/yyyy"
                elif isinstance(val, (int, float)) and col_letter in ["I", "J", "M", "N"]:
                    cell.number_format = "#,##0.00"
                elif col_letter == "Y" and val is not None:
                    cell.number_format = "@"
                    
        current_row += 1
        
    output_stream = BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)
    return output_stream


# =============================================================================
# 3.2. PARTS OVER-THE-COUNTER SALES TRANSFORMER (01P / 02P / 01PC / 02PC)
# =============================================================================
def parse_parts_sales_file(file_obj_or_path):
    """
    อ่านและแปลงโครงสร้างรายงานการขายอะไหล่ (เช่น AftersalePart2026.xlsx)
    สกัดเฉพาะบิลขายอะไหล่หน้าร้าน (01P, 02P) และใบลดหนี้ (01PC, 02PC)
    """
    import re
    wb = openpyxl.load_workbook(file_obj_or_path, data_only=True)
    ws = wb.active

    current_cust_code = ""
    current_cust_name = ""
    current_branch_code = "0001"
    invoices = {}

    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(row=r, column=1).value or "").strip()
        c2 = str(ws.cell(row=r, column=2).value or "").strip()
        
        if c1.startswith("สาขา:"):
            br = c1.replace("สาขา:", "").strip()
            if br == "01": current_branch_code = "0001"
            elif br == "02": current_branch_code = "0002"
            else: current_branch_code = br.zfill(4)
            continue
            
        if c1.startswith("ลูกค้า:"):
            current_cust_code = c1.replace("ลูกค้า:", "").strip()
            current_cust_name = c2
            continue
            
        if c1.startswith("รวม") or c1.lower().startswith("total") or c1.startswith("<====") or c1.startswith("บริษัท:") or c1.startswith("ฝ่าย:"):
            continue
            
        if c1.startswith("เอกสารเลขที่:"):
            continue

        date_raw = ws.cell(row=r, column=3).value
        # Match invoice patterns like 01P..., 02P..., 01PC..., 02PC...
        if c1 and (re.search(r'^\d{2}P', c1, re.IGNORECASE) or re.search(r'^\d{2}PC', c1, re.IGNORECASE)) and date_raw:
            inv_no = c1
            cust_code = str(ws.cell(row=r, column=2).value or current_cust_code).strip()
            part_desc = str(ws.cell(row=r, column=4).value or "").strip()
            qty = float(ws.cell(row=r, column=6).value or 0.0)
            retail_price = float(ws.cell(row=r, column=7).value or 0.0)
            net_sales = float(ws.cell(row=r, column=8).value or 0.0)
            cost = float(ws.cell(row=r, column=9).value or 0.0)
            vat = float(ws.cell(row=r, column=10).value or 0.0)
            
            # Parse Date
            if isinstance(date_raw, (datetime.datetime, pd.Timestamp)):
                doc_date = date_raw.date() if hasattr(date_raw, 'date') else date_raw
            elif isinstance(date_raw, str):
                try:
                    doc_date = datetime.datetime.strptime(date_raw.strip(), "%d/%m/%y").date()
                except:
                    try:
                        doc_date = datetime.datetime.strptime(date_raw.strip(), "%d/%m/%Y").date()
                    except:
                        doc_date = datetime.date.today()
            else:
                doc_date = datetime.date.today()
                
            branch = current_branch_code
            if inv_no.startswith("02"):
                branch = "0002"
            elif inv_no.startswith(("01", "03", "04", "05")):
                branch = "0001"
            
            if inv_no not in invoices:
                invoices[inv_no] = {
                    "inv_no": inv_no,
                    "cust_code": cust_code,
                    "cust_name": current_cust_name,
                    "branch": branch,
                    "doc_date": doc_date,
                    "items": [],
                    "total_net": 0.0,
                    "total_vat": 0.0,
                    "total_cost": 0.0
                }
            invoices[inv_no]["items"].append({
                "part": part_desc,
                "qty": qty,
                "net_sales": net_sales,
                "cost": cost,
                "vat": vat
            })
            invoices[inv_no]["total_net"] += net_sales
            invoices[inv_no]["total_vat"] += vat
            invoices[inv_no]["total_cost"] += cost
            
    return invoices


def transform_parts_sales_to_autoline(invoices_dict, config=None):
    """
    แปลงข้อมูลขายอะไหล่หน้าร้าน (01P / 01PC) เป็นรายการ Autoline AR Journal Import
    พร้อมลงบันทึกต้นทุนและสต็อกอะไหล่ (COGS & Inventory)
    """
    if config is None:
        config = {}
        
    rows_to_write = []
    preview_records = []
    
    total_debit_sum = 0.0
    total_credit_sum = 0.0
    total_parts_cogs = 0.0
    
    inv_revenue = 0.0
    inv_tax = 0.0
    inv_ar = 0.0
    cn_revenue = 0.0
    cn_tax = 0.0
    cn_ar = 0.0
    
    count_inv = 0
    count_cn = 0
    
    batch_idx = 1
    sorted_inv_keys = sorted(invoices_dict.keys())
    
    for inv_no in sorted_inv_keys:
        inv_data = invoices_dict[inv_no]
        cust_code = inv_data.get("cust_code", "")
        cust_name = inv_data.get("cust_name", "")
        doc_date = inv_data.get("doc_date", datetime.date.today())
        branch = inv_data.get("branch", "0001")
        
        raw_net = inv_data.get("total_net", 0.0)
        raw_vat = inv_data.get("total_vat", 0.0)
        raw_cost = inv_data.get("total_cost", 0.0)
        
        is_cn = ("PC" in inv_no.upper()) or (raw_net < 0) or (raw_vat < 0)
        
        net_amt = round(abs(raw_net), 2)
        vat_amt = round(abs(raw_vat), 2)
        gross_amt = round(net_amt + vat_amt, 2)
        cost_amt = round(abs(raw_cost), 2)
        
        doc_code = "ARC" if is_cn else "ARI"
        doc_seq = "SCREDITV" if is_cn else "SINVOICV"
        has_vat = (vat_amt > 0)
        tax_group_val = "U" if has_vat else "OS"
        crcode_val = "00000004" if is_cn else None
        
        narrative = f"{inv_no}_{cust_name}" if cust_name else inv_no
        subaccount = resolve_unified_arcode(dealerpro_code=cust_code, customer_name=cust_name, context="aftersale")
        
        if is_cn:
            count_cn += 1
            cn_revenue += net_amt
            cn_tax += vat_amt
            cn_ar += gross_amt
        else:
            count_inv += 1
            inv_revenue += net_amt
            inv_tax += vat_amt
            inv_ar += gross_amt
            
        # 1. Header Row
        header_record = {
            "type": "HEADER",
            "A": inv_no,
            "B": inv_no,
            "C": 1,
            "D": batch_idx,
            "E": None,
            "F": doc_code,
            "G": "THB",
            "H": doc_seq,
            "I": vat_amt,
            "J": gross_amt,
            "K": doc_date,
            "L": None,
            "M": inv_no,
            "N": narrative,
            "O": doc_date,
            "P": subaccount,
            "Q": None,
            "R": None,
            "S": None,
            "T": None,
            "U": tax_group_val,
            "V": None,
            "W": 30,
            "X": branch,
            "Y": crcode_val
        }
        rows_to_write.append(header_record)
        preview_records.append({
            "Invoice": inv_no,
            "Row Type": f"HEADER ({doc_code})",
            "Batch": batch_idx,
            "Line": "",
            "Doc Code": doc_code,
            "Doc Seq": doc_seq,
            "Date": doc_date.strftime("%Y-%m-%d") if hasattr(doc_date, "strftime") else str(doc_date),
            "GL Code": "",
            "Department": "",
            "Debit": "",
            "Credit": "",
            "Tax": vat_amt,
            "Total Value": gross_amt,
            "Narrative": narrative,
            "Branch": branch,
            "Subaccount": subaccount
        })
        
        # 2. Blank Row
        rows_to_write.append({"type": "BLANK"})
        
        # 3. Line 1: AR Control Account (11311001 / Dept 0000)
        ar_gl = 11311001
        ar_dept = "0000"
        ar_debit = None if is_cn else gross_amt
        ar_credit = gross_amt if is_cn else None
        
        ar_record = {
            "type": "ITEM",
            "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
            "G": "THB", "H": 1,
            "I": branch, "J": ar_dept, "K": ar_gl, "L": None,
            "M": ar_debit, "N": ar_credit, "O": narrative, "P": None, "Q": None,
            "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
            "X": None, "Y": None, "Z": None, "AA": None, "AB": None, "AC": None, "AD": None
        }
        rows_to_write.append(ar_record)
        if ar_debit is not None: total_debit_sum += ar_debit
        if ar_credit is not None: total_credit_sum += ar_credit
        
        preview_records.append({
            "Invoice": inv_no,
            "Row Type": "CREDIT (AR)" if is_cn else "DEBIT (AR)",
            "Batch": batch_idx,
            "Line": 1,
            "Doc Code": "",
            "Doc Seq": "",
            "Date": doc_date.strftime("%Y-%m-%d") if hasattr(doc_date, "strftime") else str(doc_date),
            "GL Code": str(ar_gl),
            "Department": ar_dept,
            "Debit": ar_debit if ar_debit is not None else "",
            "Credit": ar_credit if ar_credit is not None else "",
            "Tax": "",
            "Total Value": "",
            "Narrative": narrative,
            "Branch": branch,
            "Subaccount": subaccount
        })
        
        # 4. Line 2: Parts Revenue (41211001 / Dept 4002)
        parts_rev_gl = 41211001
        parts_dept = "4002"
        tax_code_val = "S" if has_vat else "O"
        rev_debit = net_amt if is_cn else None
        rev_credit = None if is_cn else net_amt
        
        rev_record = {
            "type": "ITEM",
            "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
            "G": "THB", "H": 2,
            "I": branch, "J": parts_dept, "K": parts_rev_gl, "L": None,
            "M": rev_debit, "N": rev_credit, "O": narrative, "P": None, "Q": tax_code_val,
            "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
            "X": "R", "Y": None, "Z": "J", "AA": None, "AB": "A", "AC": None, "AD": None
        }
        rows_to_write.append(rev_record)
        if rev_debit is not None: total_debit_sum += rev_debit
        if rev_credit is not None: total_credit_sum += rev_credit
        
        preview_records.append({
            "Invoice": inv_no,
            "Row Type": "DEBIT (Parts Rev)" if is_cn else "CREDIT (Parts Rev)",
            "Batch": batch_idx,
            "Line": 2,
            "Doc Code": "",
            "Doc Seq": "",
            "Date": doc_date.strftime("%Y-%m-%d") if hasattr(doc_date, "strftime") else str(doc_date),
            "GL Code": str(parts_rev_gl),
            "Department": parts_dept,
            "Debit": rev_debit if rev_debit is not None else "",
            "Credit": rev_credit if rev_credit is not None else "",
            "Tax": tax_code_val,
            "Total Value": "",
            "Narrative": narrative,
            "Branch": branch,
            "Subaccount": ""
        })
        
        # 5. Line 3 & Line 4: COGS & Inventory (if cost > 0)
        line_num = 3
        if cost_amt > 0:
            total_parts_cogs += cost_amt
            cogs_gl = 51211006
            cogs_dept = "4002"
            cogs_debit = cost_amt if not is_cn else None
            cogs_credit = None if not is_cn else cost_amt
            
            cogs_record = {
                "type": "ITEM",
                "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
                "G": "THB", "H": line_num,
                "I": branch, "J": cogs_dept, "K": cogs_gl, "L": None,
                "M": cogs_debit, "N": cogs_credit, "O": narrative, "P": None, "Q": "O",
                "R": None, "S": None, "T": None, "U": None, "V": None, "W": None,
                "X": "R", "Y": None, "Z": "J", "AA": None, "AB": "A", "AC": None, "AD": None
            }
            rows_to_write.append(cogs_record)
            if cogs_debit is not None: total_debit_sum += cogs_debit
            if cogs_credit is not None: total_credit_sum += cogs_credit
            
            preview_records.append({
                "Invoice": inv_no,
                "Row Type": "CREDIT (COGS)" if is_cn else "DEBIT (COGS)",
                "Batch": batch_idx,
                "Line": line_num,
                "Doc Code": "",
                "Doc Seq": "",
                "Date": doc_date.strftime("%Y-%m-%d") if hasattr(doc_date, "strftime") else str(doc_date),
                "GL Code": str(cogs_gl),
                "Department": cogs_dept,
                "Debit": cogs_debit if cogs_debit is not None else "",
                "Credit": cogs_credit if cogs_credit is not None else "",
                "Tax": "O",
                "Total Value": "",
                "Narrative": narrative,
                "Branch": branch,
                "Subaccount": ""
            })
            line_num += 1
            
            inv_gl = 11511112
            inv_dept = "0000"
            inv_debit = cost_amt if is_cn else None
            inv_credit = None if is_cn else cost_amt
            
            inv_stock_record = {
                "type": "ITEM",
                "B": None, "C": None, "D": batch_idx, "E": None, "F": None,
                "G": "THB", "H": line_num,
                "I": branch, "J": inv_dept, "K": inv_gl, "L": None,
                "M": inv_debit, "N": inv_credit, "O": narrative, "P": None, "Q": "O",
                "R": None, "S": None, "T": None, "U": "JEEP", "V": "JEEP-G6", "W": None,
                "X": None, "Y": None, "Z": None, "AA": None, "AB": None, "AC": None, "AD": None
            }
            rows_to_write.append(inv_stock_record)
            if inv_debit is not None: total_debit_sum += inv_debit
            if inv_credit is not None: total_credit_sum += inv_credit
            
            preview_records.append({
                "Invoice": inv_no,
                "Row Type": "DEBIT (Stock)" if is_cn else "CREDIT (Stock)",
                "Batch": batch_idx,
                "Line": line_num,
                "Doc Code": "",
                "Doc Seq": "",
                "Date": doc_date.strftime("%Y-%m-%d") if hasattr(doc_date, "strftime") else str(doc_date),
                "GL Code": str(inv_gl),
                "Department": inv_dept,
                "Debit": inv_debit if inv_debit is not None else "",
                "Credit": inv_credit if inv_credit is not None else "",
                "Tax": "O",
                "Total Value": "",
                "Narrative": narrative,
                "Branch": branch,
                "Subaccount": ""
            })
            
        rows_to_write.append({"type": "BLANK"})
        batch_idx += 1
        
    if rows_to_write and rows_to_write[-1].get("type") == "BLANK":
        rows_to_write.pop()
        
    net_revenue = round(inv_revenue - cn_revenue, 2)
    net_tax = round(inv_tax - cn_tax, 2)
    net_ar = round(inv_ar - cn_ar, 2)
    
    summary_stats = {
        "total_documents": len(invoices_dict),
        "count_inv": count_inv,
        "count_cn": count_cn,
        "total_debit": round(total_debit_sum, 2),
        "total_credit": round(total_credit_sum, 2),
        "total_parts_cogs": round(total_parts_cogs, 2),
        "net_revenue": net_revenue,
        "net_tax": net_tax,
        "net_ar": net_ar,
        "inv_revenue": round(inv_revenue, 2),
        "inv_tax": round(inv_tax, 2),
        "inv_ar": round(inv_ar, 2),
        "cn_revenue": round(cn_revenue, 2),
        "cn_tax": round(cn_tax, 2),
        "cn_ar": round(cn_ar, 2),
        "is_balanced": abs((total_debit_sum - total_credit_sum) - (inv_tax - cn_tax)) < 0.05,
        "difference": round(abs((total_debit_sum - total_credit_sum) - (inv_tax - cn_tax)), 2)
    }
    
    summary_stats["by_branch"] = split_rows_by_branch(rows_to_write)
    return rows_to_write, summary_stats, pd.DataFrame(preview_records)


# =============================================================================
# 3.5. SALES TRANSFORMER (VEHICLE SALES: 0XD / 0XDC / 0XWG / 0XWGCN)
# =============================================================================
DEFAULT_SALES_CONFIG = {
    "subaccount_default": "X0003",
    "subaccount_dn": "X0011",
    "subaccount_finance": "ARCODE FINANCE",
    "branch_default": "0001",
    "currency": "THB",
    "tax_code": "S",
    "terms": 30,
    "vehicle_cogs_gl": 51111012,
    "vehicle_cogs_dept": "2002",
    "vehicle_cogs_tax": "O",
    "vehicle_cogs_manufact": "JEEP",
    "vehicle_cogs_model": "JEEP-G6",
    "vehicle_cogs_saletype": "TRADE",
    "vehicle_inv_gl": 11511111,
    "vehicle_inv_dept": "0000",
    "vehicle_inv_tax": "O",
    "vehicle_inv_manufact": "JEEP",
    "vehicle_inv_model": "JEEP-G6",
    "categories": {
        "DEPOSIT": {
            "name": "เงินจองรถยนต์",
            "ar_gl": "11314001",      # ยอดเงินจองรวม Vat
            "ar_dept": "0000",
            "rev_gl": "21931104",     # เงินรับล่วงหน้าค่าจองก่อน Vat
            "rev_dept": "0000",
            "subaccount": "X0010"
        },
        "RED_PLATE": {
            "name": "มัดจำป้ายแดง",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "21931003",     # มัดจำป้ายแดงก่อน Vat
            "rev_dept": "0000",
            "subaccount": "X0007"
        },
        "REGISTRATION": {
            "name": "รายได้ค่าจดทะเบียน",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "49121004",     # รายได้ค่าจด/ค่าดำเนินการก่อน Vat
            "rev_dept": "2002",
            "subaccount": "X0009"
        },
        "ACCESSORIES": {
            "name": "รายได้ค่าอุปกรณ์ตกแต่งต่างๆ",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "41111003",     # รายได้ค่าอุปกรณ์ต่างๆก่อน Vat
            "rev_dept": "2002",
            "subaccount": "X0008"
        },
        "FEE": {
            "name": "รายได้ค่าธรรมเนียม",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "49291009",     # ค่าธรรมเนียม
            "rev_dept": "2002",
            "subaccount": "X0003"
        },
        "PARTS_DEPOSIT": {
            "name": "มัดจำอะไหล่",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "21931004",     # มัดจำอะไหล่
            "rev_dept": "0000",
            "subaccount": "D0001"
        },
        "COMM_FINANCE": {
            "name": "รายได้ค่าคอมไฟแนนซ์",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "49121001",     # รายได้ commission finance ก่อน Vat
            "rev_dept": "2002",
            "subaccount": "ARCODE FINANCE"
        },
        "CAR_SALE_CASH": {
            "name": "ขายรถยนต์ (ขายสด)",
            "ar_gl": "11311001",      # ลูกหนี้การค้า
            "ar_dept": "0000",
            "rev_gl": "41111001",     # รายได้ขายรถยอดก่อน Vat
            "rev_dept": "2002",
            "subaccount": "X0003"
        },
        "CAR_SALE_CREDIT": {
            "name": "ขายรถยนต์ (ขายเชื่อ/ไฟแนนซ์)",
            "ar_gl": "11311001",      # ลูกหนี้การค้าไฟแนนซ์
            "ar_dept": "0000",
            "rev_gl": "41111001",     # รายได้ขายรถยอดก่อน Vat
            "rev_dept": "2002",
            "subaccount": "ARCODE FINANCE"
        }
    }
}

FINANCE_KEYWORDS = [
    'ธนาคาร', 'ลิสซิ่ง', 'ลีสซิ่ง', 'แคปปิตอล', 'ไฟแนนซ์',
    'bank', 'leasing', 'capital', 'finance', 'auto'
]

def resolve_sales_branch(invoice_number):
    inv_str = str(invoice_number or "").strip()
    if inv_str.startswith("02"):
        return "0002"
    return "0001"

def is_finance_customer(customer_name):
    c_str = str(customer_name or "").lower().strip()
    return any(k in c_str for k in FINANCE_KEYWORDS)

def classify_description_text(desc):
    d = str(desc or '').lower().strip()
    if not d:
        return 'DEPOSIT'
        
    if 'มัดจำอะไหล่' in d or ('มัดจำ' in d and 'อะไหล่' in d) or 'parts deposit' in d:
        return 'PARTS_DEPOSIT'
        
    if any(k in d for k in ['ค่าธรรมเนียม', 'ธรรมเนียม', 'fee']):
        return 'FEE'
        
    if any(k in d for k in ['ป้ายแดง', 'ป้ายเเดง', 'มัดจำป้าย']):
        return 'RED_PLATE'
        
    if any(k in d for k in ['คอมไฟแนนซ์', 'ค่าคอมไฟแนนซ์', 'คอมมิชชั่นไฟแนนซ์', 'ค่าคอมมิชชั่นไฟแนนซ์', 'comm', 'finan']):
        return 'COMM_FINANCE'
        
    if any(k in d for k in ['จดทะเบียน', 'ค่าจด', 'ค่าดำเนินการ', 'คัดป้าย', 'ป้ายขาว', 'รูดบัตร']):
        return 'REGISTRATION'
        
    if any(k in d for k in ['ฟิล์ม', 'film', 'เคลือบ', 'อุปกรณ์', 'แคมเปญ', 'มัดจำส่วนลด', 'ดาวน์', 'ผ้ายาง', 'กล้อง', 'wall box', 'wallbox', 'ม่าน', 'เบาะ', 'wrap', 'อะไหล่']):
        return 'ACCESSORIES'
        
    if any(k in d for k in ['เงินจอง', 'จองสิทธิ์', 'ลดหนี้เงินจอง', 'หัก เงินจอง', 'จองรถ', 'มัดจำจอง', 'มัดจำ', 'ลดหนี้']):
        return 'DEPOSIT'
        
    if any(k in d for k in ['สินค้ารถ', 'discount', 'รถยนต์', 'ค่างวดแรก', 'วันส่งมอบ']):
        return 'CAR_SALE_CASH'
        
    return 'DEPOSIT'

def classify_sales_file(file_or_stream, filename=""):
    """
    Intelligently classifies an uploaded Excel file into one of:
    - 'VAT'   : Sales VAT Report (e.g. 2026VatReport...)
    - 'GL'    : All Category General Ledger (e.g. บัญชีแยกประเภท2026(AllCategory)...)
    - 'STOCK' : CarDetail / TestData / StockNumber (e.g. รายงานยอดการขาย(CarDetail), TestData...)
    - 'COST'  : Master Cost Detail (e.g. รายละเอียดต้นทุน, VehicleCost...)
    - 'UNKNOWN'
    """
    fn = filename.lower()
    # Priority 1: Filename patterns
    if any(k in fn for k in ['vatreport', 'ภาษีขาย', 'salevat', 'vat_report']):
        return 'VAT'
    if any(k in fn for k in ['บัญชีแยกประเภท', 'allcategory', 'generalledger']):
        return 'GL'
    if any(k in fn for k in ['cardetail', 'รายงานยอดการขาย', 'testdata', 'stocknumber']):
        return 'STOCK'
    if any(k in fn for k in ['รายละเอียดต้นทุน', 'vehiclecost', 'total costs']):
        return 'COST'
        
    # Priority 2: Inspect content if filename is generic
    try:
        if hasattr(file_or_stream, "seek"):
            file_or_stream.seek(0)
        wb = openpyxl.load_workbook(file_or_stream, read_only=True, data_only=True)
        ws = wb.active
        sample_rows = list(ws.iter_rows(max_row=5, values_only=True))
        if hasattr(file_or_stream, "seek"):
            file_or_stream.seek(0)
        text_dump = ' '.join(str(c) for r in sample_rows for c in r if c).lower()
        if any(w in text_dump for w in ['ใบกำกับ', 'ภาษี', 'ผู้ซื้อสินค้า', 'vatreport']):
            return 'VAT'
        if any(w in text_dump for w in ['สมุดรายวัน', 'เลขที่บัญชี', 'เดบิต', 'เครดิต', 'บัญชีแยกประเภท']):
            return 'GL'
        if any(w in text_dump for w in ['v43', 'list รายละเอียดต้นทุนรถ', 'สถานะสต็อค']):
            return 'COST'
        if any(w in text_dump for w in ['base', 'fltclm', 'net sale', 'stock no', 'cust inv']):
            return 'STOCK'
    except Exception:
        if hasattr(file_or_stream, "seek"):
            file_or_stream.seek(0)
    return 'UNKNOWN'

def load_sales_vat_report(file_or_files):
    if not isinstance(file_or_files, (list, tuple)):
        file_list = [file_or_files]
    else:
        file_list = file_or_files

    records = []
    seen_invoices = set()
    target_prefixes = tuple(f"{b:02d}{p}" for b in range(1, 10) for p in ['D', 'DC', 'WG', 'WGCN']) + ('HD',)

    for f in file_list:
        wb = openpyxl.load_workbook(f, data_only=True)
        ws = wb.active

        for r in range(2, ws.max_row + 1):
            seq = ws.cell(row=r, column=1).value
            inv = ws.cell(row=r, column=2).value

            if inv is None or str(seq).strip() in ['รวม', 'Total'] or str(inv).strip() in ['รวม', 'Total']:
                continue

            inv_str = str(inv).strip()

            if not inv_str.startswith(target_prefixes):
                continue

            if inv_str.startswith(('HA', 'CA')):
                continue

            if inv_str in seen_invoices:
                continue

            dt_val = ws.cell(row=r, column=3).value
            cust_name = str(ws.cell(row=r, column=4).value or '').strip()
            tax_id = str(ws.cell(row=r, column=5).value or '').strip()

            net_val = ws.cell(row=r, column=7).value
            vat_val = ws.cell(row=r, column=8).value
            gross_val = ws.cell(row=r, column=9).value

            try:
                f_net = float(net_val) if net_val is not None else 0.0
                f_vat = float(vat_val) if vat_val is not None else 0.0
                f_gross = float(gross_val) if gross_val is not None else 0.0
            except (ValueError, TypeError):
                continue

            if f_net == 0.0 and f_vat == 0.0 and f_gross == 0.0:
                continue

            parsed_date = None
            if dt_val:
                if isinstance(dt_val, (datetime.date, datetime.datetime)):
                    parsed_date = dt_val
                else:
                    parts = str(dt_val).strip().split('/')
                    if len(parts) == 3:
                        try:
                            d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
                            year = 2000 + y if y < 100 else y
                            parsed_date = datetime.datetime(year, m, d)
                        except:
                            pass
            if not parsed_date:
                parsed_date = datetime.datetime.now()

            seen_invoices.add(inv_str)
            records.append({
                "seq": seq,
                "invoice_number": inv_str,
                "doc_date": parsed_date,
                "doc_date_str": parsed_date.strftime("%d/%m/%y"),
                "customer_name": cust_name,
                "tax_id": tax_id,
                "net_amount": f_net,
                "vat_amount": f_vat,
                "gross_amount": f_gross,
                "is_credit_note": (f_net < 0 or 'DC' in inv_str or 'WGCN' in inv_str)
            })

    return pd.DataFrame(records)

def load_gl_descriptions(file_or_path):
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    ws = wb.active
    
    gl_map = {}
    for r in range(3, ws.max_row + 1):
        doc = ws.cell(row=r, column=10).value
        if not doc:
            continue
        doc_str = str(doc).strip()
        acc = str(ws.cell(row=r, column=3).value or '').strip()
        desc_str = str(ws.cell(row=r, column=12).value or '').strip()
        cr = ws.cell(row=r, column=9).value
        dr = ws.cell(row=r, column=8).value
        
        f_cr = float(cr) if cr is not None and isinstance(cr, (int, float)) else None
        f_dr = float(dr) if dr is not None and isinstance(dr, (int, float)) else None
        
        if doc_str not in gl_map:
            gl_map[doc_str] = []
        gl_map[doc_str].append({
            "acc": acc,
            "desc": desc_str,
            "cr": f_cr,
            "dr": f_dr,
            "row": r
        })
        
    return gl_map

def clean_customer_name(name):
    if not name:
        return ""
    import re
    s = str(name).strip()
    s = re.sub(r'\s*\((สำนักงานใหญ่|สนญ\.|สาขาที่\s*\d+|สาขา\s*\d+|สนง\.\s*ใหญ่)\s*\)', '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s+(สำนักงานใหญ่|สนญ\.|สาขาที่\s*\d+)$', '', s, flags=re.IGNORECASE)
    return s.strip()

def load_stock_numbers(file_or_path, return_maps=False):
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    ws = wb.active
    stock_by_inv = {}
    fin_coy_by_inv = {}
    vin_by_inv = {}
    vin_to_stk = {}
    stk_to_vin = {}
    
    # Auto-detect column layout:
    # Layout A (StockNumber2026): Col 1 = Stock (N0...), Col 2 = VIN, Col 3 = FinCode, Col 5 = Invoice
    # Layout B (TestData): Col 1 = VIN (L1...), Col 2 = Invoice (01WG...), Col 5 = Stock (N0...)
    # Layout C (CarDetail): Col 1 = Stock (N0...), Col 2 = VIN (L1...), Col 3 = Invoice (01WG...)
    detected_layout = 'A'
    for r in range(1, min(15, ws.max_row + 1)):
        c1_val = str(ws.cell(row=r, column=1).value or '').strip()
        c2_val = str(ws.cell(row=r, column=2).value or '').strip()
        c3_val = str(ws.cell(row=r, column=3).value or '').strip()
        c5_val = str(ws.cell(row=r, column=5).value or '').strip()
        if 'WG' in c2_val and c5_val.startswith('N'):
            detected_layout = 'B'
            break
        elif c1_val.startswith('N0') and 'WG' in c3_val:
            detected_layout = 'C'
            break
            
    for r in range(1, ws.max_row + 1):
        if detected_layout == 'B':
            vin_val = ws.cell(row=r, column=1).value
            inv_val = ws.cell(row=r, column=2).value
            stk_val = ws.cell(row=r, column=5).value
            stk_no = str(stk_val).strip() if stk_val else ""
            inv_no = str(inv_val).strip() if inv_val else ""
            vin_no = str(vin_val).strip() if vin_val else ""
            if inv_no and 'WG' in inv_no:
                if stk_no and stk_no.startswith('N'):
                    stock_by_inv[inv_no] = stk_no
                if vin_no and len(vin_no) >= 8:
                    vin_by_inv[inv_no] = vin_no
            if stk_no and stk_no.startswith('N') and vin_no and len(vin_no) >= 8:
                vin_to_stk[vin_no] = stk_no
                vin_to_stk[vin_no[-8:]] = stk_no
                stk_to_vin[stk_no] = vin_no
        elif detected_layout == 'C':
            stk_val = ws.cell(row=r, column=1).value
            vin_val = ws.cell(row=r, column=2).value
            inv_val = ws.cell(row=r, column=3).value
            stk_no = str(stk_val).strip() if stk_val else ""
            vin_no = str(vin_val).strip() if vin_val else ""
            inv_no = str(inv_val).strip() if inv_val else ""
            if inv_no and 'WG' in inv_no:
                if stk_no and stk_no.startswith('N'):
                    stock_by_inv[inv_no] = stk_no
                if vin_no and len(vin_no) >= 8:
                    vin_by_inv[inv_no] = vin_no
            if stk_no and stk_no.startswith('N') and vin_no and len(vin_no) >= 8:
                vin_to_stk[vin_no] = stk_no
                vin_to_stk[vin_no[-8:]] = stk_no
                stk_to_vin[stk_no] = vin_no
        else:
            c1 = ws.cell(row=r, column=1).value
            c2 = ws.cell(row=r, column=2).value
            c3 = ws.cell(row=r, column=3).value
            c5 = ws.cell(row=r, column=5).value
            stk_no = str(c1).strip() if c1 is not None else ""
            vin_no = str(c2).strip() if c2 is not None else ""
            c3_str = str(c3).strip() if c3 is not None else ""
            inv_no = str(c5).strip() if c5 is not None else ""
            if c1 and str(c1).strip().startswith('N0') and c5:
                if inv_no:
                    stock_by_inv[inv_no] = stk_no
                    if c3_str:
                        fin_coy_by_inv[inv_no] = c3_str
                    if c2_str:
                        vin_by_inv[inv_no] = c2_str
            if stk_no and stk_no.startswith('N') and vin_no and len(vin_no) >= 8:
                vin_to_stk[vin_no] = stk_no
                vin_to_stk[vin_no[-8:]] = stk_no
                stk_to_vin[stk_no] = vin_no
    if return_maps:
        return stock_by_inv, fin_coy_by_inv, vin_by_inv, vin_to_stk, stk_to_vin
    return stock_by_inv, fin_coy_by_inv, vin_by_inv

def load_vehicle_costs(file_or_path):
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    ws = wb.active
    cost_by_stock = {}
    for r in range(1, ws.max_row + 1):
        c1 = ws.cell(row=r, column=1).value
        if c1 and str(c1).strip().startswith('N0'):
            stk_no = str(c1).strip()
            cost_val = ws.cell(row=r, column=5).value
            if cost_val is not None:
                try:
                    cost_by_stock[stk_no] = float(cost_val)
                except (ValueError, TypeError):
                    pass
    return cost_by_stock

DEFAULT_FINANCE_DATA = {
    "by_code": {
        "1005": "A0005",
        "1011": "A0011",
        "1104": "A0107",
        "1163": "A0168",
        "1333": "A0339",
        "1391": "A0397",
        "1152": "A0465",
        "1485": "K0001",
        "1102": "T0006",
        "3508": "K0009",
        "2449": "B0001",
    },
    "list": [
        ("1005", "A0005", "ธนาคารไทยพาณิชย์ จำกัด (มหาชน)"),
        ("1011", "A0011", "บริษัท ลีสซิ่งกสิกรไทย จำกัด"),
        ("1104", "A0107", "ธนาคารทหารไทยธนชาต จำกัด (มหาชน)"),
        ("1163", "A0168", "บริษัท ไทยโอริกซ์ลีสซิ่ง จำกัด (สำนักงานใหญ่)"),
        ("1333", "A0339", "บริษัท ภัทรลิสซิ่ง จำกัด (มหาชน)"),
        ("1391", "A0397", "บริษัท เอ็มยูเอฟจี เอฟแอนด์แอล (ประเทศไทย) จำกัด"),
        ("1152", "A0465", "บริษัท อัลฟ่า เอกซ์ จำกัด (สำนักงานใหญ่)"),
        ("1485", "K0001", "ธนาคารกรุงศรีอยุธยา จำกัด (มหาชน)"),
        ("1102", "T0006", "ธนาคารทิสโก้ จำกัด(มหาชน)"),
        ("3508", "K0009", "บริษัท กรุงเทพแกรนด์แปซิฟิคลีส จำกัด (มหาชน) (สำนักงานใหญ่)"),
        ("2449", "B0001", "บริษัท บีเอ็มดับเบิลยู ลิสซึ่ง (ประเทศไทย) จำกัด ( สำนักงานใหญ่ )"),
        ("", "X0003", "บริษัท ซีเจ แคปปิตอล จำกัด"),
        ("", "X0003", "บริษัท ซูมิ ลิซ ลิสซิ่ง จำกัด"),
        ("", "X0003", "บริษัท ทีจี แคปปิตอล จํากัด"),
        ("", "X0003", "บริษัท กรุงไทย มิซูโฮ ลีสซิ่ง จำกัด"),
        ("", "X0003", "ซีเจ แคปปิตอล"),
        ("", "X0003", "ทีจี แคปปิตอล"),
        ("", "X0003", "ซูมิ ลิซ"),
        ("", "X0003", "มิซูโฮ ลีสซิ่ง"),
        ("", "X0003", "ซีเจ"),
        ("", "X0003", "ทีจี"),
        ("", "X0003", "ซูมิ"),
        ("", "X0003", "มิซูโฮ"),
    ]
}

def load_finance_codes(file_or_path=None):
    fin_by_code = dict(DEFAULT_FINANCE_DATA["by_code"])
    fin_list = list(DEFAULT_FINANCE_DATA["list"])
    if file_or_path:
        try:
            wb = openpyxl.load_workbook(file_or_path, data_only=True)
            ws = wb.active
            for r in range(2, ws.max_row + 1):
                d_pro = str(ws.cell(r, 1).value or '').strip()
                autoline = str(ws.cell(r, 2).value or '').strip()
                c_name = str(ws.cell(r, 3).value or '').strip()
                if autoline:
                    fin_list.append((d_pro, autoline, c_name))
                    if d_pro:
                        fin_by_code[d_pro] = autoline
        except Exception:
            pass
    return {"by_code": fin_by_code, "list": fin_list}

def resolve_finance_subaccount(inv_no, cust_name, fin_coy_code=None, fin_data=None, default_code="X0003"):
    # If custom fin_data was uploaded and differs from default, check it first
    if fin_data and fin_data != DEFAULT_FINANCE_DATA:
        by_code = fin_data.get("by_code", {})
        f_list = fin_data.get("list", [])
        if fin_coy_code and str(fin_coy_code).strip() in by_code:
            return by_code[str(fin_coy_code).strip()]
        c = str(cust_name or '').strip()
        if c:
            for d_pro, autoline, f_name in f_list:
                clean_f = f_name.replace('บริษัท', '').replace('จำกัด', '').replace('จํากัด', '').replace('(มหาชน)', '').replace('(สำนักงานใหญ่)', '').replace('ธนาคาร', '').strip()
                if clean_f and clean_f in c:
                    return autoline
            for d_pro, autoline, f_name in f_list:
                if f_name and f_name in c:
                    return autoline
                    
    # Unified 3-way resolution (DealerPro Code = Autoline Code = Customer Name)
    matched = resolve_unified_arcode(dealerpro_code=fin_coy_code, customer_name=cust_name, context="sale", default_override=None)
    if matched:
        return matched
    return default_code
            
def load_vehicle_gl_cogs(file_or_path):
    import re
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    ws = wb.active
    
    # First pass: map VIN to Stock number from descriptions across the sheet
    vin_to_stock = {}
    for r in range(2, ws.max_row + 1):
        for c in (10, 11, 12):
            val = str(ws.cell(r, c).value or '').strip()
            m = re.search(r'(N0\d+)[#\-_ ]*([A-Z0-9]{6,17})', val)
            if m:
                stk, vin = m.group(1), m.group(2)
                vin_to_stock[vin] = stk
                if len(vin) >= 6:
                    vin_to_stock[vin[-6:]] = stk
                    vin_to_stock[vin[-8:]] = stk
                    
    cogs_map = {}
    for r in range(2, ws.max_row + 1):
        acc = str(ws.cell(r, 3).value or '').strip()
        tt = str(ws.cell(r, 6).value or '').strip()
        # Account 511001 with TT == '2' contains actual vehicle sales cost (both ARI and ARC)
        if (acc == '511001' or acc.startswith('511')) and tt == '2':
            doc = str(ws.cell(r, 10).value or '').strip()
            dr = ws.cell(r, 8).value
            cr = ws.cell(r, 9).value
            desc = str(ws.cell(r, 12).value or '').strip()
            sub = str(ws.cell(r, 11).value or '').strip()
            
            amt = dr if dr is not None and dr != '' else cr
            if doc and amt is not None and amt != '':
                try:
                    f_amt = abs(float(amt))
                except (ValueError, TypeError):
                    continue
                if f_amt > 0:
                    m_stk = re.search(r'(N0\d+)', desc)
                    stk_no = m_stk.group(1) if m_stk else ""
                    m_vin = re.search(r'([A-Z0-9]{8,17})', desc)
                    vin_no = m_vin.group(1) if m_vin else ""
                    if not stk_no and vin_no:
                        stk_no = vin_to_stock.get(vin_no, vin_to_stock.get(vin_no[-6:], vin_to_stock.get(vin_no[-8:], '')))
                    ident = stk_no or vin_no or ""
                    
                    if doc not in cogs_map or cogs_map[doc]["cost"] == 0:
                        cogs_map[doc] = {
                            "cost": f_amt,
                            "stock_no": stk_no,
                            "vin": vin_no,
                            "identifier": ident,
                            "desc": desc,
                            "model_code": sub
                        }
    return cogs_map

def load_vehicle_profit(file_or_path):
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    ws = wb.active
    vin_to_stk = {}
    vin_to_cost = {}
    stk_to_cost = {}
    stk_to_vin = {}
    stk_to_model = {}
    
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(r, 1).value or '').strip()
        c3 = str(ws.cell(r, 3).value or '').strip()
        m_name = str(ws.cell(r, 4).value or '').strip()
        m_var = str(ws.cell(r, 5).value or '').strip()
        c9 = ws.cell(r, 9).value
        
        if c1.startswith('N0'):
            if c3:
                vin_to_stk[c3] = c1
                stk_to_vin[c1] = c3
                if len(c3) >= 8:
                    vin_to_stk[c3[-8:]] = c1
            if m_name or m_var:
                stk_to_model[c1] = f"{m_name} {m_var}".strip()
            if c9 is not None:
                try:
                    f_cost = float(c9)
                    stk_to_cost[c1] = f_cost
                    if c3:
                        vin_to_cost[c3] = f_cost
                        if len(c3) >= 8:
                            vin_to_cost[c3[-8:]] = f_cost
                except (ValueError, TypeError):
                    pass
                    
    return {
        "vin_to_stk": vin_to_stk,
        "vin_to_cost": vin_to_cost,
        "stk_to_cost": stk_to_cost,
        "stk_to_vin": stk_to_vin,
        "stk_to_model": stk_to_model
    }

def classify_dn_line(acc, desc):
    d = str(desc or '').lower().strip()
    # 1. ฟิล์ม / อุปกรณ์ตกแต่ง Accessory (21931101) - เฉพาะรายการฟิล์มและอุปกรณ์ตกแต่ง
    if any(k in d for k in ['ฟิล์ม', 'film', 'เคลือบแก้ว', 'เคลือบเบาะ', 'อุปกรณ์ตกแต่ง', 'อุปกรณ์ตกเเต่ง', 'package', 'แพคเกจ', 'แพ็คเกจ', 'xenith', 'phantom', 'wall box', 'wall charge', 'เบาะ', 'wrap', 'warp car', 'warb car', 'ม่าน', 'ชุดแต่ง']):
        return '21931101', 'อุปกรณ์ตกแต่ง Accessory'
    # 2. หักค่าเทรดอิน (21700007)
    if any(k in d for k in ['เทรดอิน', 'trade in', 'trade-in', 'เทรด-อิน']) or acc == '611001':
        return '21700007', 'หักค่าเทรดอิน'
    # 3. มัดจำป้ายแดง (21931003)
    if any(k in d for k in ['ป้ายแดง', 'มัดจำป้ายแดง', 'ค่าป้ายแดง', 'ป้ายเเดง']) or acc == '216005':
        return '21931003', 'มัดจำป้ายแดง'
    # 4. เงินดาวน์ / หัก เงินจองรถยนต์ / ลดหนี้เงินจองรถยนต์ (21931002)
    if any(k in d for k in ['เงินดาวน์', 'ค่าเงินดาวน์', 'ค่ารถยนต์', 'เงินจอง', 'หักเงินจอง', 'หัก เงินจอง', 'ลดหนี้เงินจอง', 'ลดหนี้ เงินจอง']) or acc in ('216004', '216003'):
        return '21931002', 'เงินดาวน์ / หักเงินจองรถยนต์'
    # 5. ค่างวดแรก (21931009)
    if 'ค่างวดแรก' in d or acc == '216006':
        return '21931009', 'ค่างวดแรก'
    # 6. ประกันสินเชื่อ (21931007)
    if any(k in d for k in ['ประกัน', 'คุ้มครองสินเชื่อ', 'ล็อคมูลค่ารถ']) or acc == '216007':
        return '21931007', 'ประกันสินเชื่อ'
    # 7. จดทะเบียน (21931006)
    if any(k in d for k in ['จดทะเบียน', 'สลับป้าย', 'คัดป้าย', 'บริการจดทะเบียน']):
        return '21931006', 'จดทะเบียน'
    # 8. อย่างอื่นนอกเหนือจากในนี้ (21931099) - รายการอื่นๆ ที่ไม่มีหมวดหมู่ (เช่น ค่าขอใช้เลข, ค่าตรวจนอก, ค่ารถสไลด์, ค่าทำเรื่องเปลี่ยนสี ฯลฯ)
    return '21931099', 'อย่างอื่นนอกเหนือจากในนี้'

def load_dn_transactions_from_gl(gl_file_or_path, df_vat=None, stock_dict=None, vin_dict=None, vin_to_stk=None):
    if hasattr(gl_file_or_path, "seek"):
        gl_file_or_path.seek(0)
    wb = openpyxl.load_workbook(gl_file_or_path, data_only=True)
    ws = wb.active
    
    # 1. Build Sub -> Customer Name map
    sub_to_cust = {}
    inv_to_cust = {}
    if df_vat is not None and hasattr(df_vat, "iterrows") and not df_vat.empty:
        for _, r in df_vat.iterrows():
            inv = str(r.get("invoice_number", "")).strip()
            cname = str(r.get("customer_name", "")).strip()
            if inv and cname:
                inv_to_cust[inv] = cname

    sub_to_wg = defaultdict(set)
    dns = defaultdict(lambda: {
        'branch': '', 'sub': '', 'date': '', 'rows': [],
        'total_dr': 0.0, 'total_cr': 0.0, 'ar_lines': [], 'non_ar_lines': []
    })
    dncs = defaultdict(lambda: {
        'branch': '', 'sub': '', 'date': '', 'rows': [],
        'total_dr': 0.0, 'total_cr': 0.0, 'ar_lines': [], 'non_ar_lines': []
    })

    for r in range(2, ws.max_row + 1):
        doc = ws.cell(r, 10).value
        if not doc:
            continue
        doc = str(doc).strip()
        sub = str(ws.cell(r, 11).value or '').strip()
        acc = str(ws.cell(r, 3).value or '').strip()
        dr = ws.cell(r, 8).value
        cr = ws.cell(r, 9).value
        desc = str(ws.cell(r, 12).value or '').strip()
        date_val = str(ws.cell(r, 7).value or '').strip()
        
        if sub and doc in inv_to_cust and sub not in sub_to_cust:
            sub_to_cust[sub] = inv_to_cust[doc]
            
        m = re.match(r'^([0-9]{2})(DNC|DN|WG)(\d+)', doc)
        if not m:
            continue
        br, dtype, seq = m.groups()
        
        if dtype == 'WG':
            if sub and sub not in ['1101', '1102', '1485', '1486']:
                sub_to_wg[sub].add(doc)
            continue
            
        f_dr = float(dr) if dr is not None and dr != '' else 0.0
        f_cr = float(cr) if cr is not None and cr != '' else 0.0
        target = dncs if dtype == 'DNC' else dns
        
        target[doc]['branch'] = br
        target[doc]['date'] = date_val[:10]
        if sub and sub != 'CustCode':
            target[doc]['sub'] = sub
        target[doc]['total_dr'] += f_dr
        target[doc]['total_cr'] += f_cr
        
        row_info = {'r': r, 'acc': acc, 'dr': f_dr, 'cr': f_cr, 'sub': sub, 'desc': desc}
        target[doc]['rows'].append(row_info)
        if acc.startswith(('112', '113')):
            target[doc]['ar_lines'].append(row_info)
        else:
            target[doc]['non_ar_lines'].append(row_info)

    if hasattr(gl_file_or_path, "seek"):
        gl_file_or_path.seek(0)

    # 2. Export ALL DN (ARI) and DNC (ARC) without auto-cancellation
    all_dn_docs = []
    for doc, d in sorted(dns.items()):
        all_dn_docs.append((doc, d, False))
    for doc, d in sorted(dncs.items()):
        all_dn_docs.append((doc, d, True))

    # 3. Build Structured DN & DNC List
    dn_records = []
    for doc, d, is_cn in all_dn_docs:
        sub = d['sub'] or 'X0003'
        cust_name = sub_to_cust.get(sub, sub)
        
        stk_no = ""
        vin_no = ""
        for r in d['rows']:
            m_s = re.search(r'(N0\d{5})', r['desc'])
            if m_s and not stk_no:
                stk_no = m_s.group(1)
            m_v = re.search(r'([A-Z0-9]{17}|TB\d{6})', r['desc'])
            if m_v and not vin_no:
                vin_no = m_v.group(1)
                
        if not stk_no and stock_dict and sub in sub_to_wg:
            for wg_doc in sub_to_wg[sub]:
                if wg_doc in stock_dict:
                    stk_no = stock_dict[wg_doc]
                    if vin_dict and wg_doc in vin_dict:
                        vin_no = vin_dict[wg_doc]
                    break

        if not stk_no and vin_no and vin_to_stk:
            stk_no = vin_to_stk.get(vin_no, vin_to_stk.get(vin_no[-8:] if len(vin_no) >= 8 else "")) or ""

        net_ar = sum(r['dr'] + r['cr'] for r in d['ar_lines'])
        abs_gross = round(abs(net_ar), 2)
        
        items = []
        for r in d['non_ar_lines']:
            gl_code, gl_name = classify_dn_line(r['acc'], r['desc'])
            if r['cr'] is not None and r['cr'] < 0:
                amt = abs(r['cr'])
                is_deduction = False
            else:
                amt = abs(r['dr'])
                is_deduction = True
                
            items.append({
                'gl': gl_code,
                'name': gl_name,
                'desc': r['desc'],
                'amt': amt,
                'is_deduction': is_deduction
            })
            
        dn_records.append({
            'doc': doc,
            'is_cn': is_cn,
            'net_ar': round(net_ar, 2),
            'branch': d['branch'],
            'date': d['date'],
            'subaccount': sub,
            'customer_name': cust_name,
            'gross_amount': abs_gross,
            'stock_no': stk_no,
            'vin_no': vin_no,
            'items': items
        })
        
    return dn_records

# =============================================================================
# TRANSFORMATION ENGINE
# =============================================================================
def transform_sales_to_autoline(df_vat, gl_dict, stock_dict=None, cost_dict=None, fin_coy_dict=None, fin_data=None, vehicle_gl_dict=None, vin_dict=None, vehicle_profit_dict=None, user_config=None, dn_records=None, vin_to_stk_map=None, stk_to_vin_map=None):
    import copy
    cfg = copy.deepcopy(DEFAULT_SALES_CONFIG)
    if user_config:
        for k, v in user_config.items():
            if k == "categories" and isinstance(v, dict):
                for cat_name, cat_overrides in v.items():
                    if cat_name in cfg["categories"]:
                        cfg["categories"][cat_name].update(cat_overrides)
            else:
                cfg[k] = v
                
    if gl_dict is None:
        gl_dict = {}
    if stock_dict is None:
        stock_dict = {}
    if cost_dict is None:
        cost_dict = {}
    if fin_coy_dict is None:
        fin_coy_dict = {}
    if vin_dict is None:
        vin_dict = {}
    if vehicle_profit_dict is None:
        vehicle_profit_dict = {}
        
    rows_to_write = []
    preview_rows = []
    missing_records = []
    
    from collections import defaultdict
    branch_batches = defaultdict(int)
    branch_rows = defaultdict(list)
    branch_previews = defaultdict(list)
    branch_stats_data = defaultdict(lambda: {
        "total_invoices": 0,
        "total_batches": 0,
        "total_debit": 0.0,
        "total_credit": 0.0,
        "total_tax": 0.0,
        "total_vehicle_cost": 0.0,
        "matched_cost_count": 0,
    })
    
    # Doc Type Grouping (0XD vs 0XWG)
    doc_type_batches = defaultdict(int)
    doc_type_rows = defaultdict(list)
    doc_type_previews = defaultdict(list)
    doc_type_stats_data = defaultdict(lambda: {
        "total_invoices": 0,
        "total_batches": 0,
        "total_debit": 0.0,
        "total_credit": 0.0,
        "total_tax": 0.0,
        "total_vehicle_cost": 0.0,
        "matched_cost_count": 0,
    })
    
    global_batch_idx = 1
    total_debit_sum = 0.0
    total_credit_sum = 0.0
    total_tax_sum = 0.0
    total_vehicle_cost = 0.0
    matched_cost_count = 0
    
    cat_counts = {k: 0 for k in cfg["categories"].keys()}
    cat_values = {k: 0.0 for k in cfg["categories"].keys()}
    unmatched_gl_count = 0
    
    def add_entry(rec, b, dg, g_idx, b_idx, dt_idx):
        if rec.get("type") == "BLANK":
            rows_to_write.append({"type": "BLANK"})
            branch_rows[b].append({"type": "BLANK"})
            doc_type_rows[dg].append({"type": "BLANK"})
        else:
            rows_to_write.append(dict(rec, D=g_idx))
            branch_rows[b].append(dict(rec, D=b_idx))
            doc_type_rows[dg].append(dict(rec, D=dt_idx))
    
    for _, row in df_vat.iterrows():
        inv_no = row["invoice_number"]
        doc_date = row["doc_date"]
        doc_date_str = row["doc_date_str"]
        cust_name = row["customer_name"]
        clean_cust = clean_customer_name(cust_name)
        
        net_val = float(row["net_amount"])
        vat_val = float(row["vat_amount"])
        gross_val = float(row["gross_amount"])
        is_cn = bool(row["is_credit_note"])
        
        abs_tax = abs(vat_val)
        abs_gross = abs(gross_val)
        abs_net = abs(net_val)
        
        branch = resolve_sales_branch(inv_no)
        branch_batches[branch] += 1
        b_batch_idx = branch_batches[branch]
        g_batch_idx = global_batch_idx
        
        is_wg = 'WG' in inv_no
        doc_group = "0XWG" if is_wg else "0XD"
        doc_type_batches[doc_group] += 1
        dt_batch_idx = doc_type_batches[doc_group]
        
        add_record = lambda rec, _b=branch, _dg=doc_group, _g=g_batch_idx, _bi=b_batch_idx, _dti=dt_batch_idx: add_entry(rec, _b, _dg, _g, _bi, _dti)
                
        doc_code = "ARC" if is_cn else "ARI"
        doc_seq = "SCREDITV" if is_cn else "SINVOICV"
        
        gl_lines = gl_dict.get(inv_no, [])
        if not gl_lines and not is_wg:
            unmatched_gl_count += 1
            
        # Fixed Defaults as required by Autoline constraints
        cogs_mfg = str(cfg.get("vehicle_cogs_manufact", "JEEP"))
        cogs_model = str(cfg.get("vehicle_cogs_model", "JEEP-G6"))
        cogs_sale = str(cfg.get("vehicle_cogs_saletype", "TRADE"))
        inv_mfg = str(cfg.get("vehicle_inv_manufact", "JEEP"))
        inv_model = str(cfg.get("vehicle_inv_model", "JEEP-G6"))
        
        # Resolve Vehicle Data (Stock No, VIN, and Cost)
        car_cost = 0.0
        stk_no = ""
        vin_no = ""
        
        if is_wg:
            # 1. Primary from Vehicle GL (511001)
            if vehicle_gl_dict and inv_no in vehicle_gl_dict:
                vgl_entry = vehicle_gl_dict[inv_no]
                car_cost = vgl_entry.get("cost", 0.0)
                stk_no = vgl_entry.get("stock_no") or ""
                vin_no = vgl_entry.get("vin") or ""
                if not stk_no and vgl_entry.get("identifier", "").startswith("N0"):
                    stk_no = vgl_entry.get("identifier")
                    
            # 2. Supplementary / Fallback from Stock and VIN dictionaries (from StockNumber file)
            if not stk_no and stock_dict:
                stk_no = stock_dict.get(inv_no, "")
                
            if not vin_no and vin_dict:
                vin_no = vin_dict.get(inv_no, "")
                
            # 3. Supplementary from Vehicle Profit or Stock cross-referencing (via VIN or Stock No cross-referencing)
            v_stk_map = {}
            s_vin_map = {}
            v_cost_map = {}
            s_cost_map = {}
            if vehicle_profit_dict:
                v_stk_map.update(vehicle_profit_dict.get("vin_to_stk", {}))
                s_vin_map.update(vehicle_profit_dict.get("stk_to_vin", {}))
                v_cost_map.update(vehicle_profit_dict.get("vin_to_cost", {}))
                s_cost_map.update(vehicle_profit_dict.get("stk_to_cost", {}))
            if vin_to_stk_map:
                v_stk_map.update(vin_to_stk_map)
            if stk_to_vin_map:
                s_vin_map.update(stk_to_vin_map)
                
                # Map VIN -> Stock No
                if not stk_no and vin_no:
                    stk_no = v_stk_map.get(vin_no, v_stk_map.get(vin_no[-8:] if len(vin_no) >= 8 else "")) or ""
                    
                # Map Stock No -> VIN
                if not vin_no and stk_no:
                    vin_no = s_vin_map.get(stk_no, "") or ""
                    
                # Recover missing Cost
                if car_cost <= 0:
                    if vin_no and vin_no in v_cost_map:
                        car_cost = v_cost_map[vin_no]
                    elif vin_no and len(vin_no) >= 8 and vin_no[-8:] in v_cost_map:
                        car_cost = v_cost_map[vin_no[-8:]]
                    elif stk_no and stk_no in s_cost_map:
                        car_cost = s_cost_map[stk_no]
                        
            # 4. Fallback from Legacy Cost dict
            if car_cost <= 0 and stk_no and cost_dict:
                car_cost = cost_dict.get(stk_no, 0.0)
                
            # Da's Template: {inv_no}_{Customer_Name}_{VIN (last 8 chars)}
            vin_str = str(vin_no or "").strip()
            vin_short = vin_str[-8:] if len(vin_str) >= 8 else vin_str
            if vin_short:
                narrative = f"{inv_no}_{clean_cust}_{vin_short}" if clean_cust else f"{inv_no}_{vin_short}"
            else:
                narrative = f"{inv_no}_{clean_cust}" if clean_cust else inv_no
        else:
            narrative = f"{inv_no}_{cust_name}" if cust_name else inv_no
            
        if len(narrative) > 75:
            narrative = narrative[:75]
            
        itemized_lines = []
        
        if is_wg:
            fin_coy = fin_coy_dict.get(inv_no, "") if fin_coy_dict else ""
            fin_code = resolve_finance_subaccount(inv_no, cust_name, fin_coy, fin_data, default_code=None)
            
            if fin_code:
                if fin_code == "X0003":
                    cat_key = "CAR_SALE_CASH"
                    subaccount = "X0003"
                else:
                    cat_key = "CAR_SALE_CREDIT"
                    subaccount = fin_code
            elif is_finance_customer(cust_name):
                cat_key = "CAR_SALE_CREDIT"
                subaccount = cfg.get("subaccount_finance", "ARCODE FINANCE")
            else:
                cat_key = "CAR_SALE_CASH"
                subaccount = cfg["categories"]["CAR_SALE_CASH"]["subaccount"]
                
            cat_cfg = cfg["categories"][cat_key]
            itemized_lines.append({
                "category": cat_key,
                "gl": cat_cfg["rev_gl"],
                "dept": cat_cfg["rev_dept"],
                "net_amount": abs_net,
                "line_narrative": narrative
            })
            
        else:
            # 0XD / 0XDC: Check if fee line (FEE) is present along with other revenue lines
            rev_candidates = [
                l for l in gl_lines
                if l.get("cr") is not None and l["cr"] < 0 and (
                    str(l.get("acc", "")).startswith(("4", "216", "219")) or
                    not str(l.get("acc", "")).startswith(("213", "112", "G"))
                )
            ]
            
            has_fee = any(classify_description_text(l.get("desc", "")) == "FEE" for l in rev_candidates)
            split_lines_done = False
            
            if has_fee and len(rev_candidates) > 1:
                cat_amounts = {}
                for l in rev_candidates:
                    c_key = classify_description_text(l.get("desc", ""))
                    c_amt = abs(float(l.get("cr", 0.0)))
                    cat_amounts[c_key] = cat_amounts.get(c_key, 0.0) + c_amt
                    
                tot_rev = sum(cat_amounts.values())
                if tot_rev > 0 and "FEE" in cat_amounts and len(cat_amounts) > 1:
                    allocated = 0.0
                    # Put other categories first (e.g. ACCESSORIES), and FEE last
                    ordered_cats = [c for c in cat_amounts if c != "FEE"] + ["FEE"]
                    for idx_c, c_key in enumerate(ordered_cats):
                        if idx_c == len(ordered_cats) - 1:
                            c_net = round(abs_net - allocated, 2)
                        else:
                            c_net = round(abs_net * (cat_amounts[c_key] / tot_rev), 2)
                            allocated += c_net
                            
                        c_cfg = cfg["categories"].get(c_key, cfg["categories"]["ACCESSORIES"])
                        itemized_lines.append({
                            "category": c_key,
                            "gl": c_cfg["rev_gl"],
                            "dept": c_cfg["rev_dept"],
                            "net_amount": c_net,
                            "line_narrative": narrative
                        })
                    split_lines_done = True
                    primary_cat = ordered_cats[0]
                    subaccount = cfg["categories"].get(primary_cat, cfg["categories"]["ACCESSORIES"]).get("subaccount", "X0008")
                    matched_corp = resolve_unified_arcode(dealerpro_code=None, customer_name=cust_name, context="sale", default_override=None)
                    if matched_corp and matched_corp != "X0003":
                        subaccount = matched_corp
                        
            if not split_lines_done:
                cat_priority = ['PARTS_DEPOSIT', 'FEE', 'COMM_FINANCE', 'REGISTRATION', 'ACCESSORIES', 'RED_PLATE', 'DEPOSIT']
                main_cat = 'DEPOSIT'
                if gl_lines:
                    found_cats = set()
                    for l in gl_lines:
                        d = l.get('desc', '')
                        if d:
                            found_cats.add(classify_description_text(d))
                    for p in cat_priority:
                        if p in found_cats:
                            main_cat = p
                            break
                else:
                    c_cat = classify_description_text(cust_name)
                    if c_cat in ['PARTS_DEPOSIT', 'FEE', 'COMM_FINANCE', 'REGISTRATION', 'ACCESSORIES', 'RED_PLATE']:
                        main_cat = c_cat
                            
                main_cat_cfg = cfg["categories"].get(main_cat, cfg["categories"]["DEPOSIT"])
                itemized_lines.append({
                    "category": main_cat,
                    "gl": main_cat_cfg["rev_gl"],
                    "dept": main_cat_cfg["rev_dept"],
                    "net_amount": abs_net,
                    "line_narrative": narrative
                })
                
                if main_cat == "PARTS_DEPOSIT":
                    subaccount = "D0001"
                elif main_cat == "COMM_FINANCE":
                    fin_code = resolve_finance_subaccount(inv_no, cust_name, "", fin_data, default_code=None)
                    if fin_code:
                        subaccount = fin_code
                    else:
                        subaccount = main_cat_cfg["subaccount"]
                else:
                    subaccount = main_cat_cfg["subaccount"]
                    matched_corp = resolve_unified_arcode(dealerpro_code=None, customer_name=cust_name, context="sale", default_override=None)
                    if matched_corp and matched_corp != "X0003":
                        subaccount = matched_corp
                        
        main_cat = itemized_lines[0]["category"]
        main_cat_cfg = cfg["categories"].get(main_cat, cfg["categories"]["DEPOSIT"])
        
        ar_dept = main_cat_cfg.get("ar_dept", cfg.get("ar_department", "0000"))
        ar_gl = int(main_cat_cfg.get("ar_gl", cfg.get("ar_gl_code", 11311001)))
        
        for itm in itemized_lines:
            c_name = itm["category"]
            if c_name in cat_counts:
                cat_counts[c_name] += 1
                cat_values[c_name] += itm["net_amount"]
        
        # Header Record
        header_record = {
            "type": "HEADER",
            "A": inv_no,
            "B": inv_no,
            "C": 1,
            "D": None,
            "E": None,
            "F": doc_code,
            "G": cfg["currency"],
            "H": doc_seq,
            "I": abs_tax,
            "J": abs_gross,
            "K": doc_date,
            "L": None,
            "M": inv_no,
            "N": narrative,
            "O": doc_date,
            "P": subaccount,
            "Q": None,
            "R": None,
            "S": None,
            "T": None,
            "U": "U",
            "V": None,
            "W": int(cfg.get("terms", 30)),
            "X": branch,
            "Y": "00000004" if is_cn else None
        }
        add_record(header_record)
        
        # Blank Row immediately following Header (Autoline specification)
        add_record({"type": "BLANK"})
        
        # Line 1: AR / Bank Line
        line1_debit = abs_gross if not is_cn else None
        line1_credit = abs_gross if is_cn else None
        
        line1_record = {
            "type": "DETAIL",
            "D": None,
            "G": cfg["currency"],
            "H": 1,
            "I": branch,
            "J": ar_dept,
            "K": ar_gl,
            "L": stk_no if (is_wg and stk_no) else None,
            "M": line1_debit,
            "N": line1_credit,
            "O": narrative
        }
        add_record(line1_record)
        
        # Line 2+: Revenue / Liability Lines
        line_num = 2
        for itm in itemized_lines:
            itm_net = itm["net_amount"]
            itm_debit = itm_net if is_cn else None
            itm_credit = itm_net if not is_cn else None
            
            itm_gl_str = str(itm.get("gl", "")).strip()
            is_veh_line = is_wg or itm_gl_str in ["41111003", "49121001", "49121004"]
            
            line_record = {
                "type": "DETAIL",
                "D": None,
                "G": cfg["currency"],
                "H": line_num,
                "I": branch,
                "J": itm["dept"],
                "K": itm["gl"],
                "L": stk_no if (is_wg and stk_no) else None,
                "M": itm_debit,
                "N": itm_credit,
                "O": narrative if is_wg else itm["line_narrative"],
                "Q": cfg["tax_code"],
                "U": cogs_mfg if is_veh_line else None,
                "V": cogs_model if is_veh_line else None,
                "W": cogs_sale if is_veh_line else None
            }
            add_record(line_record)
            line_num += 1
            
        # Vehicle Cost Lines (Primary: Vehicle GL 511001, Fallback: Legacy Stock & Cost files)
        if car_cost > 0:
            cogs_gl = int(cfg.get("vehicle_cogs_gl", 51111012))
            cogs_dept = str(cfg.get("vehicle_cogs_dept", "2002"))
            cogs_tax = cfg.get("vehicle_cogs_tax", "O")
            
            cogs_debit = car_cost if not is_cn else None
            cogs_credit = None if not is_cn else car_cost
            
            # Line 3: COGS (51111012)
            cogs_record = {
                "type": "DETAIL",
                "D": None,
                "G": cfg["currency"],
                "H": line_num,
                "I": branch,
                "J": cogs_dept,
                "K": cogs_gl,
                "L": stk_no if stk_no else None,
                "M": cogs_debit,
                "N": cogs_credit,
                "O": narrative,
                "Q": cogs_tax,
                "U": cogs_mfg,
                "V": cogs_model,
                "W": cogs_sale
            }
            add_record(cogs_record)
            if cogs_debit is not None:
                total_debit_sum += cogs_debit
            if cogs_credit is not None:
                total_credit_sum += cogs_credit
            line_num += 1
            
            # Line 4: Inventory (11511111)
            inv_gl = int(cfg.get("vehicle_inv_gl", 11511111))
            inv_dept = str(cfg.get("vehicle_inv_dept", "0000"))
            inv_tax = cfg.get("vehicle_inv_tax", "O")
            
            inv_debit = car_cost if is_cn else None
            inv_credit = car_cost if not is_cn else None
            
            inv_record = {
                "type": "DETAIL",
                "D": None,
                "G": cfg["currency"],
                "H": line_num,
                "I": branch,
                "J": inv_dept,
                "K": inv_gl,
                "L": stk_no if stk_no else None,
                "M": inv_debit,
                "N": inv_credit,
                "O": narrative,
                "Q": inv_tax,
                "U": inv_mfg,
                "V": inv_model,
                "W": None
            }
            add_record(inv_record)
            if inv_debit is not None:
                total_debit_sum += inv_debit
            if inv_credit is not None:
                total_credit_sum += inv_credit
            line_num += 1
            
            matched_cost_count += 1
            total_vehicle_cost += car_cost
            
        add_record({"type": "BLANK"})
        
        total_tax_sum += abs_tax
        if not is_cn:
            total_debit_sum += abs_gross
            total_credit_sum += abs_net
        else:
            total_credit_sum += abs_gross
            total_debit_sum += abs_net
            
        p_row = {
            "Batch": b_batch_idx,
            "Invoice": inv_no,
            "Type": doc_code,
            "Date": doc_date_str,
            "Branch": branch,
            "Category": main_cat_cfg["name"],
            "Customer": clean_cust if is_wg else cust_name,
            "Subaccount": subaccount,
            "Net": abs_net if not is_cn else -abs_net,
            "VAT": abs_tax if not is_cn else -abs_tax,
            "Gross": abs_gross if not is_cn else -abs_gross,
            "Stock No": stk_no or "",
            "VIN": vin_no or "",
            "Vehicle Cost": car_cost if car_cost > 0 else 0.0,
            "Items": len(itemized_lines) + (2 if car_cost > 0 else 0)
        }
        preview_rows.append(p_row)
        branch_previews[branch].append(p_row)
        doc_type_previews[doc_group].append(p_row)
        
        # Missing Data Tracking
        gaps = []
        gap_details = []
        if is_wg:
            if not stk_no:
                gaps.append("ไม่มีเลขสต๊อกรถ (Stock No)")
                gap_details.append("คอลัมน์ L (SUFFIX) ว่างเปล่า")
            if not vin_no:
                gaps.append("ไม่มีเลขตัวถัง (VIN)")
                gap_details.append("คำอธิบายไม่มีเลขตัวถัง VIN")
            if not is_cn and car_cost <= 0:
                gaps.append("ไม่มีบันทึกต้นทุนรถ (Cost = 0)")
                gap_details.append("ไม่มีการลงบันทึกต้นทุน Line 3 และ 4")
            if subaccount == "ARCODE FINANCE":
                gaps.append("ไม่พบรหัสไฟแนนซ์เฉพาะ")
                gap_details.append("ใช้ Subaccount กลางเป็น ARCODE FINANCE")
        else:
            if not gl_lines and not is_wg:
                gaps.append("ไม่พบในรายงาน GL ทั่วไป")
                gap_details.append("ใช้หมวดเริ่มต้นเป็นเงินจอง (GL 21311003 แผนก 0000)")
            if subaccount == "ARCODE FINANCE":
                gaps.append("ไม่พบรหัสไฟแนนซ์เฉพาะ")
                gap_details.append("ใช้ Subaccount กลางเป็น ARCODE FINANCE")
                
        if gaps:
            missing_records.append({
                "Invoice": inv_no,
                "Type": doc_code,
                "Branch": branch,
                "Group": doc_group,
                "Customer": cust_name,
                "Gross": abs_gross if not is_cn else -abs_gross,
                "Missing_Fields": ", ".join(gaps),
                "Details": " | ".join(gap_details)
            })
        
        b_st = branch_stats_data[branch]
        b_st["total_invoices"] += 1
        b_st["total_batches"] = b_batch_idx
        b_st["total_tax"] += abs_tax
        if not is_cn:
            b_st["total_debit"] += abs_gross
            b_st["total_credit"] += abs_net
        else:
            b_st["total_credit"] += abs_gross
            b_st["total_debit"] += abs_net
        if car_cost > 0:
            b_st["matched_cost_count"] += 1
            b_st["total_vehicle_cost"] += car_cost
            
        dt_st = doc_type_stats_data[doc_group]
        dt_st["total_invoices"] += 1
        dt_st["total_batches"] = dt_batch_idx
        dt_st["total_tax"] += abs_tax
        if not is_cn:
            dt_st["total_debit"] += abs_gross
            dt_st["total_credit"] += abs_net
        else:
            dt_st["total_credit"] += abs_gross
            dt_st["total_debit"] += abs_net
        if car_cost > 0:
            dt_st["matched_cost_count"] += 1
            dt_st["total_vehicle_cost"] += car_cost
            
        global_batch_idx += 1

    if dn_records:
        for dn_rec in dn_records:
            inv_no = dn_rec['doc']
            branch = resolve_sales_branch(inv_no)
            branch_batches[branch] += 1
            b_batch_idx = branch_batches[branch]
            g_batch_idx = global_batch_idx
            
            doc_group = "0XDN"
            doc_type_batches[doc_group] += 1
            dt_batch_idx = doc_type_batches[doc_group]
            
            add_record = lambda rec, _b=branch, _dg=doc_group, _g=g_batch_idx, _bi=b_batch_idx, _dti=dt_batch_idx: add_entry(rec, _b, _dg, _g, _bi, _dti)
            
            is_cn = bool(dn_rec.get('is_cn', False))
            doc_code = "ARC" if is_cn else "ARI"
            doc_seq = "SCREDITV" if is_cn else "SINVOICV"
            abs_tax = 0.0
            abs_gross = dn_rec['gross_amount']
            abs_net = abs_gross
            
            stk_no = dn_rec['stock_no']
            vin_no = dn_rec['vin_no']
            cust_name = dn_rec['customer_name']
            clean_cust = clean_customer_name(cust_name)
            raw_dn_sub = dn_rec['subaccount']
            matched_dn_corp = resolve_unified_arcode(dealerpro_code=raw_dn_sub, customer_name=cust_name, context="sale", default_override=None)
            if matched_dn_corp and matched_dn_corp != "X0003":
                subaccount = matched_dn_corp
            else:
                subaccount = cfg.get("subaccount_dn", "X0011")
            doc_date_str = dn_rec['date']
            dn_date_obj = None
            if doc_date_str:
                parts = str(doc_date_str).strip().split('/')
                if len(parts) == 3:
                    try:
                        d, m, y = int(parts[0]), int(parts[1]), int(parts[2])
                        year = 2000 + y if y < 100 else y
                        dn_date_obj = datetime.datetime(year, m, d)
                    except:
                        pass
                elif '-' in str(doc_date_str):
                    parts = str(doc_date_str).strip().split('-')
                    if len(parts) == 3:
                        try:
                            dn_date_obj = datetime.datetime(int(parts[0]), int(parts[1]), int(parts[2]))
                        except:
                            pass
            dn_date_val = dn_date_obj if dn_date_obj else doc_date_str
            
            vin_str = str(vin_no or "").strip()
            vin_short = vin_str[-8:] if len(vin_str) >= 8 else vin_str
            if vin_short:
                narrative = f"{inv_no}_{clean_cust}_{vin_short}" if clean_cust else f"{inv_no}_{vin_short}"
            else:
                narrative = f"{inv_no}_{clean_cust}" if clean_cust else inv_no
            if len(narrative) > 75:
                narrative = narrative[:75]
                
            header_record = {
                "type": "HEADER",
                "A": inv_no,
                "B": inv_no,
                "C": 1,
                "D": None,
                "E": None,
                "F": doc_code,
                "G": cfg["currency"],
                "H": doc_seq,
                "I": abs_tax,
                "J": abs_gross,
                "K": dn_date_val,
                "L": None,
                "M": inv_no,
                "N": narrative,
                "O": dn_date_val,
                "P": subaccount,
                "Q": None,
                "R": None,
                "S": None,
                "T": None,
                "U": "U",
                "V": None,
                "W": int(cfg.get("terms", 30)),
                "X": branch,
                "Y": "00000004" if is_cn else None
            }
            add_record(header_record)
            add_record({"type": "BLANK"})
            
            # Line 1: AR Line
            net_ar = dn_rec.get('net_ar', -abs_gross if is_cn else abs_gross)
            if net_ar < 0:
                line1_debit = None
                line1_credit = abs_gross
                dn_debit_sum = 0.0
                dn_credit_sum = abs_gross
            else:
                line1_debit = abs_gross if abs_gross > 0 else 0.0
                line1_credit = None
                dn_debit_sum = line1_debit
                dn_credit_sum = 0.0
            line1_record = {
                "type": "DETAIL",
                "D": None,
                "G": cfg["currency"],
                "H": 1,
                "I": branch,
                "J": "0000",
                "K": 11311001,
                "L": stk_no if stk_no else None,
                "M": line1_debit,
                "N": line1_credit,
                "O": narrative
            }
            add_record(line1_record)
            
            line_num = 2
            for itm in dn_rec['items']:
                if itm['is_deduction']:
                    dr_val = itm['amt']
                    cr_val = None
                    dn_debit_sum += dr_val
                else:
                    dr_val = None
                    cr_val = itm['amt']
                    dn_credit_sum += cr_val
                    
                line_record = {
                    "type": "DETAIL",
                    "D": None,
                    "G": cfg["currency"],
                    "H": line_num,
                    "I": branch,
                    "J": "0000",
                    "K": int(itm['gl']),
                    "L": stk_no if stk_no else None,
                    "M": dr_val,
                    "N": cr_val,
                    "O": str(itm['desc'] or '')[:75],
                    "Q": "O"
                }
                add_record(line_record)
                line_num += 1
                
            add_record({"type": "BLANK"})
            
            total_debit_sum += dn_debit_sum
            total_credit_sum += dn_credit_sum
            
            p_row = {
                "Batch": b_batch_idx,
                "Invoice": inv_no,
                "Type": doc_code,
                "Date": doc_date_str,
                "Branch": branch,
                "Category": "ใบลดหนี้ส่งมอบรถ (DNC)" if is_cn else "ใบตั้งหนี้ส่งมอบรถ (DN)",
                "Customer": clean_cust or cust_name,
                "Subaccount": subaccount,
                "Net": abs_gross if not is_cn else -abs_gross,
                "VAT": 0.0,
                "Gross": abs_gross if not is_cn else -abs_gross,
                "Stock No": stk_no or "",
                "VIN": vin_no or "",
                "Vehicle Cost": 0.0,
                "Items": len(dn_rec['items']) + 1
            }
            preview_rows.append(p_row)
            branch_previews[branch].append(p_row)
            doc_type_previews[doc_group].append(p_row)
            
            b_st = branch_stats_data[branch]
            b_st["total_invoices"] += 1
            b_st["total_batches"] = b_batch_idx
            b_st["total_tax"] += 0.0
            b_st["total_debit"] += dn_debit_sum
            b_st["total_credit"] += dn_credit_sum
            
            dt_st = doc_type_stats_data[doc_group]
            dt_st["total_invoices"] += 1
            dt_st["total_batches"] = dt_batch_idx
            dt_st["total_tax"] += 0.0
            dt_st["total_debit"] += dn_debit_sum
            dt_st["total_credit"] += dn_credit_sum
            
            global_batch_idx += 1
        
    by_branch = {}
    for b in sorted(branch_batches.keys()):
        b_st = branch_stats_data[b]
        by_branch[b] = {
            "branch": b,
            "rows": branch_rows[b],
            "total_invoices": b_st["total_invoices"],
            "total_batches": b_st["total_batches"],
            "total_debit": round(b_st["total_debit"], 2),
            "total_credit": round(b_st["total_credit"], 2),
            "total_tax": round(b_st["total_tax"], 2),
            "total_vehicle_cost": round(b_st["total_vehicle_cost"], 2),
            "matched_cost_count": b_st["matched_cost_count"],
            "preview": pd.DataFrame(branch_previews[b])
        }
        
    by_doc_type = {}
    for dt_key in ["0XD", "0XWG", "0XDN"]:
        if dt_key in doc_type_batches:
            dt_st = doc_type_stats_data[dt_key]
            by_doc_type[dt_key] = {
                "doc_type": dt_key,
                "rows": doc_type_rows[dt_key],
                "total_invoices": dt_st["total_invoices"],
                "total_batches": dt_st["total_batches"],
                "total_debit": round(dt_st["total_debit"], 2),
                "total_credit": round(dt_st["total_credit"], 2),
                "total_tax": round(dt_st["total_tax"], 2),
                "total_vehicle_cost": round(dt_st["total_vehicle_cost"], 2),
                "matched_cost_count": dt_st["matched_cost_count"],
                "preview": pd.DataFrame(doc_type_previews[dt_key])
            }
        
    summary_stats = {
        "total_invoices": len(preview_rows),
        "total_batches": global_batch_idx - 1,
        "total_debit": round(total_debit_sum, 2),
        "total_credit": round(total_credit_sum, 2),
        "total_tax": round(total_tax_sum, 2),
        "total_vehicle_cost": round(total_vehicle_cost, 2),
        "matched_cost_count": matched_cost_count,
        "unmatched_gl_count": unmatched_gl_count,
        "category_counts": {cfg["categories"][k]["name"]: cat_counts[k] for k in cat_counts},
        "category_values": {cfg["categories"][k]["name"]: cat_values[k] for k in cat_values},
        "by_branch": by_branch,
        "by_doc_type": by_doc_type,
        "missing_records": missing_records,
        "missing_count": len(missing_records),
        "missing_df": pd.DataFrame(missing_records)
    }
    
    return rows_to_write, summary_stats, pd.DataFrame(preview_rows)

# =============================================================================
# 4. STREAMLIT USER INTERFACE (MINIMALIST & ULTRA CLEAN)
# =============================================================================
st.set_page_config(
    page_title="Autoline Interface Bridge",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    .main-header {
        font-size: 2.3rem;
        font-weight: 700;
        color: #1E88E5;
        margin-bottom: 0.2rem;
    }
    .sub-header {
        font-size: 1.1rem;
        color: #546E7A;
        margin-bottom: 1.5rem;
    }
</style>
""", unsafe_allow_html=True)

base_dir = os.path.dirname(__file__)
template_path = os.path.join(base_dir, "data", "output_template.xlsx")
history_db_path = os.path.join(base_dir, "data", "export_history.db")


def _resolve_database_url():
    env_url = os.environ.get("DATABASE_URL", "").strip()
    if env_url:
        return env_url
    try:
        sec_url = st.secrets.get("DATABASE_URL", "")
        if sec_url:
            return str(sec_url).strip()
    except Exception:
        pass
    return None


HISTORY_STORE = ExportHistoryStore(history_db_path, database_url=_resolve_database_url())


def get_module_batch_token(module_key, *uploaded_objs):
    sig = compute_upload_signature(*uploaded_objs)
    sig_key = f"dedup_sig_{module_key}"
    tok_key = f"dedup_tok_{module_key}"
    if st.session_state.get(sig_key) != sig:
        st.session_state[sig_key] = sig
        st.session_state[tok_key] = f"{sig}_{datetime.datetime.now().strftime('%H%M%S%f')}"
    return st.session_state[tok_key]


def _save_downloaded_rows_cb(module_key, records, batch_token):
    if not records:
        return
    saved = HISTORY_STORE.upsert_records(module_key, records, source="download", batch_token=batch_token)
    st.session_state[f"dedup_flash_{module_key}"] = (
        f"✅ บันทึกเลขที่เอกสาร + ยอดเงิน จำนวน {saved:,} ฉบับ ลง History Log แล้ว "
        f"(การอัปโหลดรอบใหม่ถัดไปจะตัดบิลเหล่านี้ออกให้อัตโนมัติ)"
    )


def get_download_log_kwargs(module_key, rows_list, batch_token):
    if not (st.session_state.get("dedup_enabled", True) and st.session_state.get("dedup_auto_save", True)):
        return {}
    recs = extract_invoice_records(rows_list)
    if not recs:
        return {}
    return {
        "on_click": _save_downloaded_rows_cb,
        "args": (module_key, recs, batch_token),
    }


def auto_commit_to_history_if_enabled(module_key, rec_result, batch_token):
    """Automatically persists newly processed kept_records once per batch_token when dedup_auto_save is ON."""
    if not (st.session_state.get("dedup_enabled", True) and st.session_state.get("dedup_auto_save", True)):
        return 0
    if not rec_result or rec_result.get("kept_count", 0) <= 0:
        return 0
    auto_key = f"dedup_auto_committed_{module_key}"
    if st.session_state.get(auto_key) == batch_token:
        return 0
    saved = HISTORY_STORE.upsert_records(
        module_key, rec_result["kept_records"], source="auto_process", batch_token=batch_token
    )
    st.session_state[auto_key] = batch_token
    if saved > 0:
        st.info(
            f"💾 บันทึกบิลใหม่/คีย์ย้อนหลังรอบนี้ ({saved:,} ฉบับ) เข้า History Log ({HISTORY_STORE.backend_label}) ให้อัตโนมัติแล้ว"
        )
    return saved


def render_dedup_controls(module_key, module_title):
    """Renders per-module optional previous file uploader + History Log manager when dedup toggle is ON."""
    if not st.session_state.get("dedup_enabled", True):
        return None, False

    flash_msg = st.session_state.pop(f"dedup_flash_{module_key}", None)
    if flash_msg:
        st.success(flash_msg)

    counts = HISTORY_STORE.get_counts_by_module()
    mod_count = counts.get(module_key, 0)

    with st.expander(
        f"🗂️ ระบบเช็กเอกสารซ้ำ & Delta Export — {module_title} (ใน History Log: {mod_count:,} ฉบับ)",
        expanded=False,
    ):
        c1, c2 = st.columns([3, 2])
        with c1:
            prev_files = st.file_uploader(
                "แนบไฟล์ที่เคย Export / Import เข้า Autoline แล้ว (ไม่บังคับ - เลือกได้หลายไฟล์ .xlsx / .csv / .zip)",
                type=["xlsx", "xlsm", "csv", "zip"],
                accept_multiple_files=True,
                key=f"prev_files_{module_key}",
                help="ใช้ร่วมกับ History Log: ระบบจะเทียบเลขที่เอกสาร + ยอดเงิน จากทั้ง History Log และไฟล์ที่แนบนี้",
            )
            if prev_files:
                if st.button(
                    f"📥 นำเข้าไฟล์ที่แนบ ({len(prev_files)} ไฟล์) ลง History Log ถาวร",
                    key=f"imp_prev_log_{module_key}",
                    use_container_width=True,
                ):
                    parsed_prev = parse_previous_autoline_files(prev_files)
                    cnt = HISTORY_STORE.upsert_records(
                        module_key,
                        list(parsed_prev.values()),
                        source="imported_xlsx",
                        batch_token=None,
                    )
                    st.success(f"✅ นำเข้า {cnt:,} รายการลง History Log หมวด {module_title} แล้ว")
                    st.rerun()

        with c2:
            inc_changed = st.checkbox(
                '⚠️ รวมบิลที่ "เลขซ้ำแต่ยอดเงินเปลี่ยน" ลงในไฟล์ Export',
                value=False,
                key=f"inc_changed_{module_key}",
                help="ถ้าปิดไว้ ระบบจะพักบิลที่ยอดไม่ตรงกับรอบก่อนให้ตรวจสอบก่อน ไม่ส่งออกซ้ำโดยพลการ",
            )
            hist_df = HISTORY_STORE.get_module_df(module_key)
            col_h1, col_h2 = st.columns(2)
            with col_h1:
                if not hist_df.empty:
                    h_buf = BytesIO()
                    with pd.ExcelWriter(h_buf, engine="openpyxl") as writer:
                        hist_df.to_excel(writer, index=False, sheet_name="History_Log")
                    h_buf.seek(0)
                    st.download_button(
                        label=f"📤 Export Log ({len(hist_df):,})",
                        data=h_buf,
                        file_name=f"History_Log_{module_key}_{datetime.datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_hist_{module_key}",
                        use_container_width=True,
                    )
                else:
                    st.button("📤 Log ว่าง", disabled=True, key=f"dis_hist_{module_key}", use_container_width=True)
            with col_h2:
                confirm_clr = st.checkbox("ยืนยันล้าง Log", key=f"cfm_clr_{module_key}")
                if st.button("🗑️ ล้าง Log หมวดนี้", disabled=not confirm_clr, key=f"clr_hist_{module_key}", use_container_width=True):
                    HISTORY_STORE.clear_module(module_key)
                    st.success(f"ล้าง History Log หมวด {module_title} แล้ว")
                    st.rerun()

        if not hist_df.empty:
            with st.expander(f"📋 ดูรายการใน History Log ล่าสุด ({len(hist_df):,} รายการ)", expanded=False):
                st.dataframe(hist_df.head(500), use_container_width=True, height=220)

    return prev_files, inc_changed


def render_reconcile_audit_panel(module_key, rec_result, now_str, batch_token):
    """Renders Reconcile summary metrics, audit tables, and manual Confirm-to-Log action."""
    if not st.session_state.get("dedup_enabled", True) or rec_result is None:
        return

    st.markdown("### 🔄 สรุปผลเช็กเอกสารซ้ำ & Reconcile (ก่อน Export)")
    rc1, rc2, rc3, rc4, rc5 = st.columns(5)
    rc1.metric("เอกสารต้นทางรอบนี้", f"{rec_result['total_input_docs']:,} ฉบับ")
    rc2.metric("ใหม่ / ค้าง Export รอบนี้", f"{rec_result['kept_count']:,} ฉบับ")
    rc3.metric("ตัดออก (เคยเข้าแล้ว)", f"{rec_result['skipped_count']:,} ฉบับ")
    rc4.metric("เลขซ้ำแต่ยอดเงินเปลี่ยน", f"{rec_result['changed_count']:,} ฉบับ")
    rc5.metric("ซ้ำภายในไฟล์เดียว", f"{rec_result['in_file_dup_count']:,} ฉบับ")

    if rec_result["changed_count"] > 0:
        st.warning(
            f"⚠️ พบเอกสารที่เคยมีใน History Log/ไฟล์เดิม แต่ **ยอดเงินไม่ตรงกัน {rec_result['changed_count']:,} ฉบับ** "
            f"(กรุณาตรวจสอบที่แท็บ `⚠️ ยอดเงินเปลี่ยน` ด้านล่าง)"
        )

    act_c1, act_c2, act_c3 = st.columns([2, 2, 1])
    with act_c1:
        if rec_result["kept_count"] > 0:
            if st.button(
                f"💾 ยืนยันและบันทึกบิลใหม่รอบนี้ ({rec_result['kept_count']:,} ฉบับ) เข้า History Log",
                key=f"btn_commit_log_{module_key}",
                use_container_width=True,
                type="primary",
            ):
                saved = HISTORY_STORE.upsert_records(
                    module_key, rec_result["kept_records"], source="manual_confirm", batch_token=batch_token
                )
                # Rotate batch_token so immediately re-evaluated as already-exported
                st.session_state[f"dedup_tok_{module_key}"] = f"committed_{datetime.datetime.now().strftime('%H%M%S%f')}"
                st.session_state[f"dedup_flash_{module_key}"] = (
                    f"✅ บันทึก {saved:,} ฉบับลง History Log เรียบร้อย และตัดออกจากคิว Export แล้ว"
                )
                st.rerun()
        else:
            st.info("🎉 เอกสารทั้งหมดในรอบนี้ถูกตัดออกครบแล้ว (ไม่มีรายการใหม่ค้าง Export)")

    with act_c2:
        rec_excel = generate_reconcile_excel(rec_result)
        st.download_button(
            label="📥 ดาวน์โหลดรายงาน Reconcile (.xlsx)",
            data=rec_excel,
            file_name=f"Reconcile_{module_key}_{now_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_reconcile_{module_key}",
            use_container_width=True,
        )

    with act_c3:
        if st.button("🔄 Re-check Log", key=f"recheck_{module_key}", use_container_width=True, help="รีเฟรชการเทียบกับ History Log ล่าสุด"):
            st.session_state[f"dedup_tok_{module_key}"] = f"recheck_{datetime.datetime.now().strftime('%H%M%S%f')}"
            st.rerun()

    if rec_result["skipped_count"] > 0 or rec_result["changed_count"] > 0 or rec_result["in_file_dup_count"] > 0:
        with st.expander("🔍 ดูตารางแยกตามสถานะ (ตัดออกแล้ว / ยอดเงินเปลี่ยน / ใหม่ / ซ้ำในไฟล์)", expanded=(rec_result["changed_count"] > 0)):
            rt_new, rt_skip, rt_chg, rt_dup = st.tabs([
                f"✅ เตรียม Export ({rec_result['kept_count']:,})",
                f"⏭️ ตัดออกแล้ว ({rec_result['skipped_count']:,})",
                f"⚠️ ยอดเงินเปลี่ยน ({rec_result['changed_count']:,})",
                f"♻️ ซ้ำในไฟล์ ({rec_result['in_file_dup_count']:,})",
            ])
            with rt_new:
                st.dataframe(rec_result["new_df"], use_container_width=True, height=240)
            with rt_skip:
                st.dataframe(rec_result["skipped_df"], use_container_width=True, height=240)
            with rt_chg:
                st.dataframe(rec_result["changed_df"], use_container_width=True, height=240)
            with rt_dup:
                st.dataframe(rec_result["in_file_dup_df"], use_container_width=True, height=240)


# Main Header
st.markdown('<div class="main-header">🚗 Autoline Interface Bridge</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">ระบบแปลงข้อมูลบัญชีและภาษีเข้าสู่แบบฟอร์ม Autoline AR/AP Journal Import (รองรับทั้งฝ่ายบริการ Aftersales และ ฝ่ายขาย Vehicle Sales)</div>', unsafe_allow_html=True)

# Global Toggle Feature Bar
with st.container(border=True):
    tg_c1, tg_c2, tg_c3 = st.columns([2.2, 2.0, 1.8])
    with tg_c1:
        st.toggle(
            "🔄 เปิดระบบกันเลขเอกสารซ้ำ & Delta Export (History Log + เทียบไฟล์เดิม)",
            value=True,
            key="dedup_enabled",
            help="เปิดเพื่อตรวจจับเลขที่เอกสาร + ยอดเงินซ้ำ และตัดบิลที่เคย Export/Import แล้วออกอัตโนมัติ (ปิดได้ทุกเมื่อเพื่อกลับสู่โหมดเดิม)",
        )
    with tg_c2:
        if st.session_state.get("dedup_enabled", True):
            st.toggle(
                "💾 บันทึกเข้า History Log อัตโนมัติทันทีหลังประมวลผล",
                value=True,
                key="dedup_auto_save",
                help="เมื่อเปิด ระบบจะจดจำ invoice_number + ยอดเงินของบิลใหม่เข้า History Log อัตโนมัติทันทีหลังอัปโหลด/แปลงข้อมูล (และตอนกดดาวน์โหลด) โดยยังให้คุณดาวน์โหลดไฟล์ทุกสาขาในรอบนี้ได้ครบ",
            )
    with tg_c3:
        if st.session_state.get("dedup_enabled", True):
            _cnts = HISTORY_STORE.get_counts_by_module()
            st.caption(
                f"📜 **History Log ({HISTORY_STORE.backend_label}):** Service `{_cnts['service']:,}` | "
                f"Parts `{_cnts['parts']:,}` | Sales `{_cnts['sales']:,}`"
            )
            if HISTORY_STORE.backend_error:
                st.caption(f"⚠️ Postgres fallback: {HISTORY_STORE.backend_error}")
        else:
            st.caption("⚪ **โหมดปกติ (ปิดการเช็กซ้ำ):** ส่งออกเอกสารทั้งหมดในไฟล์")

tab_aftersales, tab_sales = st.tabs([
    "🔧 ฝ่ายบริการหลังการขาย (Aftersales: 01S / 02S)",
    "🚗 ฝ่ายขายรถยนต์ (Vehicle Sales: 0XD / 0XWG)"
])

# =============================================================================
# TAB 1: AFTERSALES INTERFACE
# =============================================================================
with tab_aftersales:
    subtab_service, subtab_parts = st.tabs([
        "🛠️ งานบริการศูนย์บริการ (Service Workshop: 01S / 02S)",
        "📦 งานขายอะไหล่หน้าร้าน (Parts Sales: 01P / 01PC)"
    ])

    # -------------------------------------------------------------------------
    # SUB-TAB 1: SERVICE WORKSHOP (01S / 02S)
    # -------------------------------------------------------------------------
    with subtab_service:
        col_up1, col_up2 = st.columns(2)
        with col_up1:
            st.subheader("1. อัปโหลดไฟล์ HEADER")
            st.caption("ไฟล์ที่มีเลขที่บิล, วันที่, ข้อมูลลูกค้า, และยอดรวม (.xlsx หรือ .csv)")
            header_file = st.file_uploader("เลือกไฟล์ HEADER (.xlsx / .csv)", type=["xlsx", "xls", "csv"], key="header_upload")
            
        with col_up2:
            st.subheader("2. อัปโหลดไฟล์ DETAIL")
            st.caption("ไฟล์ที่มีรายการแยกตามหมวด อะไหล่ P, ค่าแรง L, บริการ S (.xlsx หรือ .csv)")
            detail_file = st.file_uploader("เลือกไฟล์ DETAIL (.xlsx / .csv)", type=["xlsx", "xls", "csv"], key="detail_upload")

        prev_svc_files, inc_changed_svc = render_dedup_controls("service", "งานบริการ (Service)")

        if header_file and detail_file:
            try:
                now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                with st.spinner("กำลังแปลงข้อมูลและคำนวณดุลบัญชีอัตโนมัติ..."):
                    df_header, df_detail = load_and_validate_inputs(header_file, detail_file)
                    rows_to_write, summary_stats, preview_df = transform_to_autoline_data(
                        df_header, df_detail
                    )
                    svc_batch_token = None
                    svc_rec_result = None
                    if st.session_state.get("dedup_enabled", True):
                        svc_batch_token = get_module_batch_token("service", header_file, detail_file, prev_svc_files)
                        hist_map_svc = HISTORY_STORE.get_module_map("service", exclude_batch_token=svc_batch_token)
                        up_prev_svc = parse_previous_autoline_files(prev_svc_files)
                        svc_rec_result = run_dedup_and_reconcile(
                            rows_to_write, hist_map_svc, up_prev_svc, include_changed=inc_changed_svc
                        )
                        rows_to_write = svc_rec_result["kept_rows"]
                        summary_stats, preview_df = recompute_aftersales_stats_and_preview(
                            rows_to_write,
                            preview_df,
                            svc_rec_result["kept_keys"],
                            split_rows_by_branch,
                            cogs_gl=AUTOMATED_CONFIG.get("parts_cogs_gl_code", "51211006"),
                        )
                    
                st.success("✅ แปลงข้อมูลสำเร็จเรียบร้อย!")
                if svc_rec_result is not None:
                    auto_commit_to_history_if_enabled("service", svc_rec_result, svc_batch_token)
                    render_reconcile_audit_panel("service", svc_rec_result, now_str, svc_batch_token)
                
                # KPI Dashboard
                st.markdown("### 📊 สรุปตัวเลขและความสมดุลทางบัญชี (Balance Verification)")
                kpi1, kpi2, kpi3, kpi4, kpi5, kpi6 = st.columns(6)
                
                cn_label = f"Inv: {summary_stats['count_inv']:,} | CN: {summary_stats['count_cn']:,}" if summary_stats['count_cn'] > 0 else f"{summary_stats['count_inv']:,} ใบ"
                kpi1.metric("จำนวนเอกสารทั้งหมด", f"{summary_stats['total_documents']:,} ฉบับ", delta=cn_label if summary_stats['count_cn'] > 0 else None)
                
                kpi2.metric(
                    "ยอดขายสุทธิ (Revenue)", 
                    f"{summary_stats['net_revenue']:,.2f} ฿",
                    delta=f"CN: -{summary_stats['cn_revenue']:,.2f} ฿" if summary_stats['count_cn'] > 0 else None
                )
                kpi3.metric(
                    "ภาษี 7% (VAT)", 
                    f"{summary_stats['net_tax']:,.2f} ฿",
                    delta=f"CN: -{summary_stats['cn_tax']:,.2f} ฿" if summary_stats['count_cn'] > 0 else None
                )
                kpi4.metric(
                    "ยอดลูกหนี้สุทธิ (AR)", 
                    f"{summary_stats['net_ar']:,.2f} ฿",
                    delta=f"CN: -{summary_stats['cn_ar']:,.2f} ฿" if summary_stats['count_cn'] > 0 else None
                )
                kpi5.metric(
                    "ต้นทุนอะไหล่ (COGS)",
                    f"{summary_stats.get('total_parts_cogs', 0.0):,.2f} ฿",
                    delta="Dr 51211006 / Cr 11511112"
                )
                
                if summary_stats["is_balanced"]:
                    kpi6.metric("สถานะดุลบัญชี", "สมดุล 100% ✅", delta=f"ดุลครบทุกบิล ({summary_stats['total_documents']}/{summary_stats['total_documents']})")
                else:
                    kpi6.metric("สถานะดุลบัญชี", "พบเอกสารไม่ดุล ⚠️", delta=f"{summary_stats['unbalanced_count']} ฉบับ")

                # Download Section (รองรับดาวน์โหลดแยกตามสาขา DealerPro ทั้ง 5 หรือตามสาขา Autoline)
                st.markdown("---")
                st.subheader("📥 ดาวน์โหลดไฟล์สำหรับ Autoline")
                
                af_dl_choice = st.radio(
                    "เลือกรูปแบบการดาวน์โหลดไฟล์ (Aftersales):",
                    [
                        "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)",
                        "🏢 แยกตามสาขา Autoline (Branch 0001 & 0002)",
                        "📦 รวมทุกสาขาในไฟล์เดียว (Combined All Invoices)"
                    ],
                    horizontal=True,
                    key="af_dl_choice_radio"
                )

                now_str_dl = now_str

                by_branch = summary_stats.get("by_branch", {})
                b1_data = by_branch.get("0001", {"rows": [], "total_documents": 0})
                b2_data = by_branch.get("0002", {"rows": [], "total_documents": 0})
                b1_count = b1_data.get("total_documents", 0)
                b2_count = b2_data.get("total_documents", 0)

                dp_af_branches = split_rows_by_dealerpro_branch(rows_to_write)
                target_pfxs = ["01", "02", "03", "04", "05"]
                all_pfxs = sorted(set(target_pfxs).union(set(dp_af_branches.keys())))

                if af_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                    st.caption("แบ่งไฟล์ตามรหัสสาขา DealerPro ทั้ง 5 (อ้างอิงจากเลข Invoice 01..., 02..., 03..., 04..., 05...) พร้อมรันเลข Batch เริ่มจาก 1 ในแต่ละไฟล์")
                    cols_dp = st.columns(len(all_pfxs) + 1)
                    dp_excels = {}
                    
                    for idx_p, pfx in enumerate(all_pfxs):
                        p_data = dp_af_branches.get(pfx, {"rows": [], "total_documents": 0})
                        p_count = p_data["total_documents"]
                        with cols_dp[idx_p]:
                            if p_count > 0:
                                p_excel = generate_output_excel(template_path, p_data["rows"])
                                dp_excels[pfx] = p_excel
                                st.download_button(
                                    label=f"🏬 สาขา {pfx}\n({p_count:,} ฉบับ)",
                                    data=p_excel,
                                    file_name=f"Autoline_Import_AFTERSALE_BRANCH_{pfx}_{now_str}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_af_dp_{pfx}",
                                    use_container_width=True,
                                    **get_download_log_kwargs("service", p_data["rows"], svc_batch_token),
                                )
                            else:
                                st.button(f"🏬 สาขา {pfx}\n(ไม่มีข้อมูล)", disabled=True, use_container_width=True, key=f"dis_af_dp_{pfx}")
                                
                    if dp_excels:
                        import zipfile
                        dp_zip_buf = BytesIO()
                        zip_svc_dp_rows = []
                        with zipfile.ZipFile(dp_zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                            for pfx, p_excel in dp_excels.items():
                                zf.writestr(f"Autoline_Import_AFTERSALE_BRANCH_{pfx}_{now_str}.xlsx", p_excel.getvalue())
                                zip_svc_dp_rows.extend(dp_af_branches[pfx]["rows"])
                        dp_zip_buf.seek(0)
                        with cols_dp[-1]:
                            st.download_button(
                                label=f"🗂️ ดาวน์โหลด ZIP\n(รวม 5 สาขา DealerPro)",
                                data=dp_zip_buf,
                                file_name=f"Autoline_Import_AFTERSALE_DEALERPRO_5BRANCHES_{now_str}.zip",
                                mime="application/zip",
                                key="dl_af_dp_zip",
                                use_container_width=True,
                                **get_download_log_kwargs("service", zip_svc_dp_rows, svc_batch_token),
                            )
                elif af_dl_choice == "🏢 แยกตามสาขา Autoline (Branch 0001 & 0002)":
                    st.caption("โครงสร้าง Autoline AR/AP (ARI / ARC) แบ่งตามสาขาใน Autoline: สาขา 01, 03, 04, 05 เข้า **Branch 0001** และ สาขา 02 เข้า **Branch 0002**")

                    col_dl1, col_dl2, col_dl3, col_dl4 = st.columns(4)
                    excel_b1 = None
                    excel_b2 = None

                    with col_dl1:
                        if b1_count > 0:
                            excel_b1 = generate_output_excel(template_path, b1_data["rows"])
                            st.download_button(
                                label=f"🏢 Branch 0001 ({b1_count:,} ใบ)\n(สาขา 01, 03, 04, 05)",
                                data=excel_b1,
                                file_name=f"Autoline_Import_AFTERSALE_BRANCH0001_{now_str}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="dl_af_b1",
                                use_container_width=True,
                                **get_download_log_kwargs("service", b1_data["rows"], svc_batch_token),
                            )
                        else:
                            st.button("🏢 Branch 0001 (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_af_b1")

                    with col_dl2:
                        if b2_count > 0:
                            excel_b2 = generate_output_excel(template_path, b2_data["rows"])
                            st.download_button(
                                label=f"🏢 Branch 0002 ({b2_count:,} ใบ)\n(สาขา 02 - เกษตรนวมินทร์)",
                                data=excel_b2,
                                file_name=f"Autoline_Import_AFTERSALE_BRANCH0002_{now_str}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="dl_af_b2",
                                use_container_width=True,
                                **get_download_log_kwargs("service", b2_data["rows"], svc_batch_token),
                            )
                        else:
                            st.button("🏢 Branch 0002 (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_af_b2")

                    with col_dl3:
                        if summary_stats["total_documents"] > 0:
                            excel_all = generate_output_excel(template_path, rows_to_write)
                            st.download_button(
                                label=f"📦 โหลดรวมทุกสาขา ({b1_count + b2_count:,} ใบ)\n(All Combined)",
                                data=excel_all,
                                file_name=f"Autoline_Import_AFTERSALE_ALL_{now_str}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="dl_af_all",
                                use_container_width=True,
                                **get_download_log_kwargs("service", rows_to_write, svc_batch_token),
                            )
                        else:
                            st.button("📦 โหลดรวมทุกสาขา (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_af_all")

                    with col_dl4:
                        if excel_b1 is not None or excel_b2 is not None:
                            import zipfile
                            zip_buf = BytesIO()
                            zip_svc_ab_rows = []
                            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                if excel_b1 is not None:
                                    zf.writestr(f"Autoline_Import_AFTERSALE_BRANCH0001_{now_str}.xlsx", excel_b1.getvalue())
                                    zip_svc_ab_rows.extend(b1_data["rows"])
                                if excel_b2 is not None:
                                    zf.writestr(f"Autoline_Import_AFTERSALE_BRANCH0002_{now_str}.xlsx", excel_b2.getvalue())
                                    zip_svc_ab_rows.extend(b2_data["rows"])
                            zip_buf.seek(0)
                            st.download_button(
                                label=f"🗂️ ดาวน์โหลด (ZIP)\n(รวมไฟล์แยก 0001 & 0002)",
                                data=zip_buf,
                                file_name=f"Autoline_Import_AFTERSALE_BRANCHES_{now_str}.zip",
                                mime="application/zip",
                                key="dl_af_zip",
                                use_container_width=True,
                                **get_download_log_kwargs("service", zip_svc_ab_rows, svc_batch_token),
                            )
                        else:
                            st.button("🗂️ ดาวน์โหลด (ZIP) (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_af_zip")
                else:
                    if summary_stats["total_documents"] > 0:
                        excel_all = generate_output_excel(template_path, rows_to_write)
                        st.download_button(
                            label=f"📦 ดาวน์โหลดรวมทุกสาขา ({summary_stats['total_documents']:,} ฉบับ)\n(Autoline_Import_AFTERSALE_ALL_{now_str}.xlsx)",
                            data=excel_all,
                            file_name=f"Autoline_Import_AFTERSALE_ALL_{now_str}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="dl_af_all_single",
                            use_container_width=True,
                            **get_download_log_kwargs("service", rows_to_write, svc_batch_token),
                        )
                    else:
                        st.button("📦 ไม่มีเอกสารใหม่ให้ดาวน์โหลด", disabled=True, use_container_width=True, key="dis_af_all_single")
                    
                # Table Preview
                st.markdown("### 🔍 ตรวจสอบข้อมูลก่อนดาวน์โหลด (Data Preview)")
                col_pf1, col_pf2 = st.columns([1, 2])
                with col_pf1:
                    if af_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                        dp_opts = ["ทุกสาขา (All)"] + [
                            f"สาขา {pfx} ({dp_af_branches.get(pfx, {}).get('total_documents', 0):,} ฉบับ)"
                            for pfx in all_pfxs if dp_af_branches.get(pfx, {}).get('total_documents', 0) > 0
                        ]
                        branch_filter_opt = st.selectbox("กรองตามสาขา DealerPro", dp_opts, key="af_branch_filter_dp")
                    else:
                        branch_filter_opt = st.selectbox(
                            "กรองตามสาขา Autoline",
                            ["ทุกสาขา (All)", f"Branch 0001 (สาขา 01, 03, 04, 05: {b1_count:,} ใบ)", f"Branch 0002 (สาขา 02: {b2_count:,} ใบ)"],
                            key="af_branch_filter"
                        )
                with col_pf2:
                    search_kw = st.text_input("ค้นหาเอกสาร (เลขที่บิล, ใบลดหนี้, เลขที่อ้างอิง, ชื่อลูกค้า หรือ Doc Code)", placeholder="เช่น 01SC26050001, ARC, HA0027, SINVOICV", key="af_search")
                
                display_df = preview_df
                if not display_df.empty:
                    if af_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                        if branch_filter_opt != "ทุกสาขา (All)":
                            sel_pfx = branch_filter_opt.split()[1]
                            display_df = display_df[display_df["Invoice"].astype(str).str.startswith(sel_pfx)]
                    else:
                        if "Branch 0001" in branch_filter_opt:
                            display_df = display_df[display_df["Branch"] == "0001"]
                        elif "Branch 0002" in branch_filter_opt:
                            display_df = display_df[display_df["Branch"] == "0002"]

                    if search_kw.strip():
                        kw = search_kw.strip().lower()
                        mask = (
                            display_df["Invoice"].astype(str).str.lower().str.contains(kw, na=False) |
                            display_df["Narrative"].astype(str).str.lower().str.contains(kw, na=False) |
                            display_df["Doc Code"].astype(str).str.lower().str.contains(kw, na=False) |
                            display_df["Doc Seq"].astype(str).str.lower().str.contains(kw, na=False) |
                            display_df["Row Type"].astype(str).str.lower().str.contains(kw, na=False)
                        )
                        display_df = display_df[mask]
                    st.dataframe(display_df, use_container_width=True, height=450)
                else:
                    st.info("ไม่มีรายการใหม่ค้าง Export ในรอบนี้")
                
            except Exception as e:
                st.error(f"เกิดข้อผิดพลาดในการประมวลผล: {str(e)}")
        else:
            st.info("💡 กรุณาอัปโหลดไฟล์ HEADER และ DETAIL ด้านบนเพื่อเริ่มต้นแปลงข้อมูลงานบริการหลังการขาย")

    # -------------------------------------------------------------------------
    # SUB-TAB 2: PARTS OVER-THE-COUNTER SALES (01P / 02P / 01PC / 02PC)
    # -------------------------------------------------------------------------
    with subtab_parts:
        st.subheader("📦 อัปโหลดรายงานการขายอะไหล่ (Parts Sales Report)")
        st.caption("ไฟล์รายงานการขายอะไหล่ เช่น `AftersalePart2026.xlsx` (มีเลขที่เอกสาร 01P/01PC, รหัสลูกค้า, อะไหล่, จำนวน, ราคาขาย, ต้นทุน, VAT)")
        parts_file = st.file_uploader("เลือกไฟล์รายงานการขายอะไหล่ (.xlsx / .xls)", type=["xlsx", "xls"], key="parts_file_upload")
        prev_parts_files, inc_changed_parts = render_dedup_controls("parts", "งานขายอะไหล่ (Parts)")
        
        if parts_file:
            try:
                now_p_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                with st.spinner("กำลังแปลงข้อมูลขายอะไหล่และคำนวณดุลบัญชีอัตโนมัติ..."):
                    invoices_dict = parse_parts_sales_file(parts_file)
                    if not invoices_dict:
                        st.warning("⚠️ ไม่พบข้อมูลบิลขายอะไหล่ (01P / 01PC) ในไฟล์ที่อัปโหลด กรุณาตรวจสอบรูปแบบไฟล์")
                    else:
                        rows_parts, stats_parts, preview_parts = transform_parts_sales_to_autoline(invoices_dict)
                        parts_batch_token = None
                        parts_rec_result = None
                        if st.session_state.get("dedup_enabled", True):
                            parts_batch_token = get_module_batch_token("parts", parts_file, prev_parts_files)
                            hist_map_parts = HISTORY_STORE.get_module_map("parts", exclude_batch_token=parts_batch_token)
                            up_prev_parts = parse_previous_autoline_files(prev_parts_files)
                            parts_rec_result = run_dedup_and_reconcile(
                                rows_parts, hist_map_parts, up_prev_parts, include_changed=inc_changed_parts
                            )
                            rows_parts = parts_rec_result["kept_rows"]
                            stats_parts, preview_parts = recompute_aftersales_stats_and_preview(
                                rows_parts,
                                preview_parts,
                                parts_rec_result["kept_keys"],
                                split_rows_by_branch,
                                cogs_gl="51211006",
                            )
                        
                        st.success(f"✅ แปลงข้อมูลขายอะไหล่สำเร็จเรียบร้อย! พบเอกสารที่จะ Export {stats_parts['total_documents']:,} ฉบับ")
                        if parts_rec_result is not None:
                            auto_commit_to_history_if_enabled("parts", parts_rec_result, parts_batch_token)
                            render_reconcile_audit_panel("parts", parts_rec_result, now_p_str, parts_batch_token)
                        
                        # KPI Dashboard
                        st.markdown("### 📊 สรุปตัวเลขและความสมดุลทางบัญชี (Balance Verification)")
                        kp1, kp2, kp3, kp4, kp5, kp6 = st.columns(6)
                        
                        cn_txt = f"Inv: {stats_parts['count_inv']:,} | CN: {stats_parts['count_cn']:,}" if stats_parts['count_cn'] > 0 else f"{stats_parts['count_inv']:,} ใบ"
                        kp1.metric("จำนวนเอกสารทั้งหมด", f"{stats_parts['total_documents']:,} ฉบับ", delta=cn_txt if stats_parts['count_cn'] > 0 else None)
                        
                        kp2.metric(
                            "ยอดขายสุทธิ (Revenue)",
                            f"{stats_parts['net_revenue']:,.2f} ฿",
                            delta=f"CN: -{stats_parts['cn_revenue']:,.2f} ฿" if stats_parts['count_cn'] > 0 else None
                        )
                        kp3.metric(
                            "ภาษี 7% (VAT)",
                            f"{stats_parts['net_tax']:,.2f} ฿",
                            delta=f"CN: -{stats_parts['cn_tax']:,.2f} ฿" if stats_parts['count_cn'] > 0 else None
                        )
                        kp4.metric(
                            "ยอดลูกหนี้สุทธิ (AR)",
                            f"{stats_parts['net_ar']:,.2f} ฿",
                            delta=f"CN: -{stats_parts['cn_ar']:,.2f} ฿" if stats_parts['count_cn'] > 0 else None
                        )
                        kp5.metric(
                            "ต้นทุนอะไหล่ (COGS)",
                            f"{stats_parts['total_parts_cogs']:,.2f} ฿",
                            delta="Dr 51211006 / Cr 11511112"
                        )
                        
                        if stats_parts["is_balanced"]:
                            kp6.metric("สถานะดุลบัญชี", "สมดุล 100% ✅", delta="ผลต่าง 0.00 บาท")
                        else:
                            kp6.metric("สถานะดุลบัญชี", "พบผลต่าง ⚠️", delta=f"{stats_parts['difference']:,.2f} บาท")
                            
                        # Download Section (Parts Sales แยกตามสาขา Autoline: 0001 และ 0002)
                        st.markdown("---")
                        st.subheader("📥 ดาวน์โหลดไฟล์สำหรับ Autoline (Parts Sales)")
                        parts_dl_choice = st.radio(
                            "เลือกรูปแบบการดาวน์โหลดไฟล์ (Parts Sales):",
                            [
                                "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)",
                                "🏢 แยกตามสาขา Autoline (Branch 0001 & 0002)",
                                "📦 รวมทุกสาขาในไฟล์เดียว (Combined All Invoices)"
                            ],
                            horizontal=True,
                            key="parts_dl_choice_radio"
                        )

                        now_p_str_dl = now_p_str

                        by_branch_parts = stats_parts.get("by_branch", {})
                        pb1_data = by_branch_parts.get("0001", {"rows": [], "total_documents": 0})
                        pb2_data = by_branch_parts.get("0002", {"rows": [], "total_documents": 0})
                        pb1_count = pb1_data.get("total_documents", 0)
                        pb2_count = pb2_data.get("total_documents", 0)

                        dp_parts_branches = split_rows_by_dealerpro_branch(rows_parts)
                        target_pfxs = ["01", "02", "03", "04", "05"]
                        all_pfxs = sorted(set(target_pfxs).union(set(dp_parts_branches.keys())))

                        if parts_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                            st.caption("แบ่งไฟล์ตามรหัสสาขา DealerPro ทั้ง 5 (อ้างอิงจากเลข Invoice 01..., 02..., 03..., 04..., 05...) พร้อมรันเลข Batch เริ่มจาก 1 ในแต่ละไฟล์")
                            cols_pdp = st.columns(len(all_pfxs) + 1)
                            dp_parts_excels = {}
                            
                            for idx_p, pfx in enumerate(all_pfxs):
                                p_data = dp_parts_branches.get(pfx, {"rows": [], "total_documents": 0})
                                p_count = p_data["total_documents"]
                                with cols_pdp[idx_p]:
                                    if p_count > 0:
                                        p_excel = generate_output_excel(template_path, p_data["rows"])
                                        dp_parts_excels[pfx] = p_excel
                                        st.download_button(
                                            label=f"🏬 สาขา {pfx}\n({p_count:,} ฉบับ)",
                                            data=p_excel,
                                            file_name=f"Autoline_Import_PARTS_BRANCH_{pfx}_{now_p_str}.xlsx",
                                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                            key=f"dl_parts_dp_{pfx}",
                                            use_container_width=True,
                                            **get_download_log_kwargs("parts", p_data["rows"], parts_batch_token),
                                        )
                                    else:
                                        st.button(f"🏬 สาขา {pfx}\n(ไม่มีข้อมูล)", disabled=True, use_container_width=True, key=f"dis_parts_dp_{pfx}")
                                        
                            if dp_parts_excels:
                                import zipfile
                                dp_parts_zip_buf = BytesIO()
                                zip_p_dp_rows = []
                                with zipfile.ZipFile(dp_parts_zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                    for pfx, p_excel in dp_parts_excels.items():
                                        zf.writestr(f"Autoline_Import_PARTS_BRANCH_{pfx}_{now_p_str}.xlsx", p_excel.getvalue())
                                        zip_p_dp_rows.extend(dp_parts_branches[pfx]["rows"])
                                dp_parts_zip_buf.seek(0)
                                with cols_pdp[-1]:
                                    st.download_button(
                                        label=f"🗂️ ดาวน์โหลด ZIP\n(รวม 5 สาขา DealerPro)",
                                        data=dp_parts_zip_buf,
                                        file_name=f"Autoline_Import_PARTS_DEALERPRO_5BRANCHES_{now_p_str}.zip",
                                        mime="application/zip",
                                        key="dl_parts_dp_zip",
                                        use_container_width=True,
                                        **get_download_log_kwargs("parts", zip_p_dp_rows, parts_batch_token),
                                    )
                        elif parts_dl_choice == "🏢 แยกตามสาขา Autoline (Branch 0001 & 0002)":
                            st.caption("โครงสร้าง Autoline AR Journal Import แบ่งตามสาขา: สาขา 01, 03, 04, 05 เข้า **Branch 0001** และ สาขา 02 เข้า **Branch 0002**")

                            col_pdl1, col_pdl2, col_pdl3, col_pdl4 = st.columns(4)
                            excel_pb1 = None
                            excel_pb2 = None

                            with col_pdl1:
                                if pb1_count > 0:
                                    excel_pb1 = generate_output_excel(template_path, pb1_data["rows"])
                                    st.download_button(
                                        label=f"🏢 Branch 0001 ({pb1_count:,} ใบ)\n(สาขา 01, 03, 04, 05)",
                                        data=excel_pb1,
                                        file_name=f"Autoline_Import_PARTS_BRANCH0001_{now_p_str}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key="dl_parts_b1",
                                        use_container_width=True,
                                        **get_download_log_kwargs("parts", pb1_data["rows"], parts_batch_token),
                                    )
                                else:
                                    st.button("🏢 Branch 0001 (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_parts_b1")

                            with col_pdl2:
                                if pb2_count > 0:
                                    excel_pb2 = generate_output_excel(template_path, pb2_data["rows"])
                                    st.download_button(
                                        label=f"🏢 Branch 0002 ({pb2_count:,} ใบ)\n(สาขา 02 - เกษตรนวมินทร์)",
                                        data=excel_pb2,
                                        file_name=f"Autoline_Import_PARTS_BRANCH0002_{now_p_str}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key="dl_parts_b2",
                                        use_container_width=True,
                                        **get_download_log_kwargs("parts", pb2_data["rows"], parts_batch_token),
                                    )
                                else:
                                    st.button("🏢 Branch 0002 (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_parts_b2")

                            with col_pdl3:
                                if stats_parts["total_documents"] > 0:
                                    excel_parts_output = generate_output_excel(template_path, rows_parts)
                                    st.download_button(
                                        label=f"📦 โหลดรวมทุกสาขา ({pb1_count + pb2_count:,} ใบ)\n(All Combined)",
                                        data=excel_parts_output,
                                        file_name=f"Autoline_Import_PARTS_ALL_{now_p_str}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key="dl_parts_all",
                                        use_container_width=True,
                                        **get_download_log_kwargs("parts", rows_parts, parts_batch_token),
                                    )
                                else:
                                    st.button("📦 โหลดรวมทุกสาขา (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_parts_all")

                            with col_pdl4:
                                if excel_pb1 is not None or excel_pb2 is not None:
                                    import zipfile
                                    pzip_buf = BytesIO()
                                    zip_p_ab_rows = []
                                    with zipfile.ZipFile(pzip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                                        if excel_pb1 is not None:
                                            zf.writestr(f"Autoline_Import_PARTS_BRANCH0001_{now_p_str}.xlsx", excel_pb1.getvalue())
                                            zip_p_ab_rows.extend(pb1_data["rows"])
                                        if excel_pb2 is not None:
                                            zf.writestr(f"Autoline_Import_PARTS_BRANCH0002_{now_p_str}.xlsx", excel_pb2.getvalue())
                                            zip_p_ab_rows.extend(pb2_data["rows"])
                                    pzip_buf.seek(0)
                                    st.download_button(
                                        label=f"🗂️ ดาวน์โหลด (ZIP)\n(รวมไฟล์แยก 0001 & 0002)",
                                        data=pzip_buf,
                                        file_name=f"Autoline_Import_PARTS_BRANCHES_{now_p_str}.zip",
                                        mime="application/zip",
                                        key="dl_parts_zip",
                                        use_container_width=True,
                                        **get_download_log_kwargs("parts", zip_p_ab_rows, parts_batch_token),
                                    )
                                else:
                                    st.button("🗂️ ดาวน์โหลด (ZIP) (ไม่มีข้อมูล)", disabled=True, use_container_width=True, key="dis_parts_zip")
                        else:
                            if stats_parts["total_documents"] > 0:
                                excel_parts_output = generate_output_excel(template_path, rows_parts)
                                st.download_button(
                                    label=f"📦 ดาวน์โหลดรวมทุกสาขา ({stats_parts['total_documents']:,} ฉบับ)\n(Autoline_Import_PARTS_ALL_{now_p_str}.xlsx)",
                                    data=excel_parts_output,
                                    file_name=f"Autoline_Import_PARTS_ALL_{now_p_str}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="dl_parts_all_single",
                                    use_container_width=True,
                                    **get_download_log_kwargs("parts", rows_parts, parts_batch_token),
                                )
                            else:
                                st.button("📦 ไม่มีเอกสารใหม่ให้ดาวน์โหลด", disabled=True, use_container_width=True, key="dis_parts_all_single")

                        # Data Preview
                        st.markdown("### 🔍 ตรวจสอบข้อมูลรายการขายอะไหล่ (Parts Data Preview)")
                        col_ppf1, col_ppf2 = st.columns([1, 2])
                        with col_ppf1:
                            if parts_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                                p_dp_opts = ["ทุกสาขา (All)"] + [
                                    f"สาขา {pfx} ({dp_parts_branches.get(pfx, {}).get('total_documents', 0):,} ฉบับ)"
                                    for pfx in all_pfxs if dp_parts_branches.get(pfx, {}).get('total_documents', 0) > 0
                                ]
                                parts_branch_filter = st.selectbox("กรองตามสาขา DealerPro", p_dp_opts, key="parts_branch_filter_dp")
                            else:
                                parts_branch_filter = st.selectbox(
                                    "กรองตามสาขา Autoline",
                                    ["ทุกสาขา (All)", f"Branch 0001 (สาขา 01, 03, 04, 05: {pb1_count:,} ใบ)", f"Branch 0002 (สาขา 02: {pb2_count:,} ใบ)"],
                                    key="parts_branch_filter"
                                )
                        with col_ppf2:
                            parts_search_kw = st.text_input(
                                "ค้นหาเอกสาร (เลขที่บิล, ชื่อลูกค้า, รหัส GL, Subaccount หรือ Narrative)",
                                placeholder="เช่น 01P26030001, 01PC, MMS, ไลอ้อน, 41211001",
                                key="parts_search_kw"
                            )

                        display_parts_df = preview_parts.copy()
                        if not display_parts_df.empty:
                            if parts_dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                                if parts_branch_filter != "ทุกสาขา (All)":
                                    sel_p_pfx = parts_branch_filter.split()[1]
                                    display_parts_df = display_parts_df[display_parts_df["Invoice"].astype(str).str.startswith(sel_p_pfx)]
                            else:
                                if "Branch 0001" in parts_branch_filter:
                                    display_parts_df = display_parts_df[display_parts_df["Branch"] == "0001"]
                                elif "Branch 0002" in parts_branch_filter:
                                    display_parts_df = display_parts_df[display_parts_df["Branch"] == "0002"]

                            if parts_search_kw.strip():
                                pkw = parts_search_kw.strip().lower()
                                pmask = (
                                    display_parts_df["Invoice"].astype(str).str.lower().str.contains(pkw, na=False) |
                                    display_parts_df["Narrative"].astype(str).str.lower().str.contains(pkw, na=False) |
                                    display_parts_df["Subaccount"].astype(str).str.lower().str.contains(pkw, na=False) |
                                    display_parts_df["GL Code"].astype(str).str.lower().str.contains(pkw, na=False) |
                                    display_parts_df["Row Type"].astype(str).str.lower().str.contains(pkw, na=False)
                                )
                                display_parts_df = display_parts_df[pmask]
                            st.dataframe(display_parts_df, use_container_width=True, height=450)
                        else:
                            st.info("ไม่มีรายการใหม่ค้าง Export ในรอบนี้")
            except Exception as e:
                st.error(f"เกิดข้อผิดพลาดในการประมวลผลขายอะไหล่: {str(e)}")
                import traceback
                st.code(traceback.format_exc())
        else:
            st.info("💡 กรุณาอัปโหลดไฟล์รายงานการขายอะไหล่ (.xlsx) ด้านบนเพื่อเริ่มต้นแปลงข้อมูลขายอะไหล่หน้าร้าน")

# =============================================================================
# TAB 2: VEHICLE SALES INTERFACE (0XD / 0XDC / 0XWG / 0XWGCN)
# =============================================================================
with tab_sales:
    # -------------------------------------------------------------------------
    # UPLOAD FILES SECTION (SINGLE MULTI-FILE UPLOADER WITH 2x2 AUTO-CLASSIFICATION)
    # -------------------------------------------------------------------------
    st.markdown("### 📁 Upload ไฟล์")
    st.caption("สามารถเลือกหรือลากไฟล์ Excel ทั้งหมดมาวางที่ช่องนี้ในครั้งเดียว ระบบจะจำแนกประเภทไฟล์ให้อัตโนมัติ")
    
    uploaded_batch = st.file_uploader(
        "เลือกหรือลากไฟล์ Excel ทั้งหมดมาวางที่นี่ (.xlsx / .xls) (เลือกได้หลายไฟล์พร้อมกัน)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="sales_batch_upload"
    )

    # Classify files from the uploaded batch
    vat_files = []
    gl_file = None
    stock_file = None
    cost_file = None
    unclassified_files = []
    
    if uploaded_batch:
        for f in uploaded_batch:
            ftype = classify_sales_file(f, f.name)
            if ftype == 'VAT':
                vat_files.append(f)
            elif ftype == 'GL' and gl_file is None:
                gl_file = f
            elif ftype == 'STOCK' and stock_file is None:
                stock_file = f
            elif ftype == 'COST' and cost_file is None:
                cost_file = f
            else:
                unclassified_files.append(f.name)

    # Check local workspace fallbacks for Stock and Cost if not uploaded
    curr_dir = os.path.dirname(__file__) if "__file__" in locals() else "."
    auto_stock_name = None
    if not stock_file:
        for kw in ["TestData", "CarDetail", "รายงานยอดการขาย", "StockNumber"]:
            cand = [f for f in os.listdir(curr_dir) if kw.lower() in f.lower() and f.endswith((".xlsx", ".xls")) and not f.startswith("~$")]
            if cand:
                auto_stock_name = cand[0]
                break

    auto_cost_name = None
    if not cost_file:
        for kw in ["รายละเอียดต้นทุน", "VehicleCost"]:
            cand = [f for f in os.listdir(curr_dir) if kw.lower() in f.lower() and f.endswith((".xlsx", ".xls")) and not f.startswith("~$")]
            if cand:
                auto_cost_name = cand[0]
                break

    # 2x2 Status Display Grid
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**1. รายงานภาษีขาย (Sales VAT Report)**")
        if vat_files:
            file_names_str = ", ".join([f"`{f.name}`" for f in vat_files])
            st.success(f"✅ ตรวจพบ {len(vat_files)} ไฟล์: {file_names_str}")
        else:
            st.info("⏳ รออัปโหลดไฟล์ (เช่น `2026VatReport...xlsx`)")

    with col2:
        st.markdown("**2. บัญชีแยกประเภททุกหมวด (All Category GL Report)**")
        if gl_file:
            st.success(f"✅ ตรวจพบ: `{gl_file.name}`")
        else:
            st.info("⏳ รออัปโหลดไฟล์ (เช่น `บัญชีแยกประเภท2026(AllCategory).xlsx`)")

    col3, col4 = st.columns(2)
    with col3:
        st.markdown("**3. ไฟล์รายงานยอดการขาย(CarDetail)**")
        if stock_file:
            st.success(f"✅ ตรวจพบจากการอัปโหลด: `{stock_file.name}`")
        elif auto_stock_name:
            st.info(f"📁 ใช้ไฟล์ในโฟลเดอร์อัตโนมัติ: `{auto_stock_name}`")
        else:
            st.caption("⚪ ไม่ได้อัปโหลด (ระบบประมวลผลต่อได้)")

    with col4:
        st.markdown("**4. รายละเอียดต้นทุน(TOTAL COSTS - NEW)**")
        if cost_file:
            st.success(f"✅ ตรวจพบจากการอัปโหลด: `{cost_file.name}`")
        elif auto_cost_name:
            st.info(f"📁 ใช้ไฟล์ในโฟลเดอร์อัตโนมัติ: `{auto_cost_name}`")
        else:
            st.caption("⚪ ไม่ได้อัปโหลด (ระบบประมวลผลต่อได้)")

    if unclassified_files:
        st.warning(f"⚠️ มีไฟล์ที่ไม่สามารถจำแนกประเภทได้: {', '.join(unclassified_files)}")
        
    # -------------------------------------------------------------------------
    # 3. ADVANCED CONFIGURATION EXPANDER
    # -------------------------------------------------------------------------
    with st.expander("⚙️ ตั้งค่า Fixed Values สำหรับฝ่ายขาย (Sales Settings)", expanded=False):
        cfg_col1, cfg_col2, cfg_col3 = st.columns(3)
        with cfg_col1:
            sales_subacc_default = st.text_input("Subaccount ลูกค้าซื้อสด / ค่าดำเนินการ (Default)", value="X0003")
            sales_subacc_red_plate = st.text_input("Subaccount มัดจำป้ายแดง (D, DC)", value="X0007")
            sales_subacc_acc = st.text_input("Subaccount อุปกรณ์ตกแต่ง (D, DC)", value="X0008")
            veh_cogs_gl = st.text_input("GL Code ต้นทุนรถ (Vehicle COGS)", value="51111012")
        with cfg_col2:
            sales_subacc_reg = st.text_input("Subaccount ค่าจดทะเบียน (D, DC)", value="X0009")
            sales_subacc_deposit = st.text_input("Subaccount เงินจองรถยนต์ (D, DC)", value="X0010")
            sales_subacc_dn = st.text_input("Subaccount ค่าใช้จ่ายวันส่งมอบ (DN, DNC)", value="X0011")
            veh_inv_gl = st.text_input("GL Code สินค้าคงเหลือ (Inventory)", value="11511111")
        with cfg_col3:
            sales_subacc_finance = st.text_input("Subaccount สถาบันการเงิน (Finance Default)", value="ARCODE FINANCE")
            sales_dept = st.text_input("รหัสแผนกฝ่ายขาย (Sales Department)", value="2002")
            veh_cogs_dept = st.text_input("Department ต้นทุนรถ", value="2002")
            veh_inv_dept = st.text_input("Department สินค้าคงเหลือ", value="0000")
            veh_mfg = st.text_input("MANUFACT (ยี่ห้อ)", value="JEEP")
            veh_model = st.text_input("MODEL (รุ่น)", value="JEEP-G6")
            veh_saletype = st.text_input("SALETYPE (ประเภทการขาย)", value="TRADE")
            
    sales_config_override = {
        "subaccount_default": sales_subacc_default,
        "subaccount_dn": sales_subacc_dn,
        "subaccount_finance": sales_subacc_finance,
        "vehicle_cogs_gl": int(veh_cogs_gl) if str(veh_cogs_gl).isdigit() else 51111012,
        "vehicle_cogs_dept": veh_cogs_dept,
        "vehicle_cogs_manufact": veh_mfg,
        "vehicle_cogs_model": veh_model,
        "vehicle_cogs_saletype": veh_saletype,
        "vehicle_inv_gl": int(veh_inv_gl) if str(veh_inv_gl).isdigit() else 11511111,
        "vehicle_inv_dept": veh_inv_dept,
        "vehicle_inv_manufact": veh_mfg,
        "vehicle_inv_model": veh_model,
    }
    sales_config_override["categories"] = {
        "DEPOSIT": {"subaccount": sales_subacc_deposit},
        "RED_PLATE": {"subaccount": sales_subacc_red_plate},
        "REGISTRATION": {"subaccount": sales_subacc_reg, "rev_dept": sales_dept},
        "ACCESSORIES": {"subaccount": sales_subacc_acc, "rev_dept": sales_dept},
        "FEE": {"subaccount": sales_subacc_default, "rev_dept": sales_dept},
        "COMM_FINANCE": {"subaccount": sales_subacc_finance, "rev_dept": sales_dept},
        "CAR_SALE_CASH": {"subaccount": sales_subacc_default, "rev_dept": sales_dept},
        "CAR_SALE_CREDIT": {"subaccount": sales_subacc_finance, "rev_dept": sales_dept}
    }
    
    prev_sales_files, inc_changed_sales = render_dedup_controls("sales", "ฝ่ายขาย (Vehicle Sales)")

    # -------------------------------------------------------------------------
    # 4. PROCESSING LOGIC
    # -------------------------------------------------------------------------
    if vat_files and gl_file:
        try:
            now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            with st.spinner("กำลังประมวลผลข้อมูลฝ่ายขาย แมปต้นทุน และจัดหมวดหมู่อัตโนมัติ..."):
                df_vat_sales = load_sales_vat_report(vat_files)
                
                # 1. Load General GL descriptions for 0XD / 0XDC bills
                gl_dict_sales = load_gl_descriptions(gl_file)
                
                # 2. Reset stream and load Vehicle GL COGS for 0XWG / 0XWGCN bills from AllCategory
                if hasattr(gl_file, "seek"):
                    gl_file.seek(0)
                veh_gl_dict_sales = load_vehicle_gl_cogs(gl_file)
                
                # Vehicle Profit (No longer needed with TestData + รายละเอียดต้นทุน)
                profit_dict_sales = None
                
                # Optional Stock file (User upload or local workspace fallback)
                stock_dict_sales, fin_coy_sales, vin_dict_sales = ({}, {}, {})
                vin_to_stk_sales, stk_to_vin_sales = ({}, {})
                if stock_file:
                    stock_dict_sales, fin_coy_sales, vin_dict_sales, vin_to_stk_sales, stk_to_vin_sales = load_stock_numbers(stock_file, return_maps=True)
                else:
                    curr_dir = os.path.dirname(__file__) if "__file__" in locals() else "."
                    cand_stocks = []
                    for kw in ["TestData", "CarDetail", "รายงานยอดการขาย", "StockNumber"]:
                        found = [f for f in os.listdir(curr_dir) if kw.lower() in f.lower() and f.endswith((".xlsx", ".xls")) and not f.startswith("~$")]
                        if found:
                            cand_stocks.extend(found)
                            break
                    if cand_stocks:
                        try:
                            stock_dict_sales, fin_coy_sales, vin_dict_sales, vin_to_stk_sales, stk_to_vin_sales = load_stock_numbers(os.path.join(curr_dir, cand_stocks[0]), return_maps=True)
                        except Exception:
                            pass

                # Master Cost fallback (User upload or local workspace fallback)
                cost_dict_sales = {}
                if cost_file:
                    try:
                        cost_dict_sales = load_vehicle_costs(cost_file)
                    except Exception as e:
                        print(f"Error loading uploaded cost file: {e}")
                else:
                    curr_dir = os.path.dirname(__file__) if "__file__" in locals() else "."
                    cand_costs = []
                    for kw in ["รายละเอียดต้นทุน", "VehicleCost"]:
                        found = [f for f in os.listdir(curr_dir) if kw.lower() in f.lower() and f.endswith((".xlsx", ".xls")) and not f.startswith("~$")]
                        if found:
                            cand_costs.extend(found)
                            break
                    if cand_costs:
                        try:
                            cost_dict_sales = load_vehicle_costs(os.path.join(curr_dir, cand_costs[0]))
                        except Exception:
                            pass
                            
                fin_data_sales = DEFAULT_FINANCE_DATA
                
                # 3. Load Active DN records from GL (excluding DNC cancellations)
                dn_records_sales = None
                try:
                    if hasattr(gl_file, "seek"):
                        gl_file.seek(0)
                    dn_records_sales = load_dn_transactions_from_gl(
                        gl_file,
                        df_vat=df_vat_sales,
                        stock_dict=stock_dict_sales,
                        vin_dict=vin_dict_sales,
                        vin_to_stk=vin_to_stk_sales
                    )
                    if hasattr(gl_file, "seek"):
                        gl_file.seek(0)
                except Exception as e:
                    print(f"Error loading DN transactions from GL: {e}")
                    import traceback
                    traceback.print_exc()
                    st.error(f"⚠️ เกิดข้อผิดพลาดในการโหลดข้อมูล DN จากไฟล์ GL: {e}")
                
                rows_sales, stats_sales, preview_sales = transform_sales_to_autoline(
                    df_vat_sales,
                    gl_dict_sales,
                    stock_dict=stock_dict_sales,
                    cost_dict=cost_dict_sales,
                    fin_coy_dict=fin_coy_sales,
                    fin_data=fin_data_sales,
                    vehicle_gl_dict=veh_gl_dict_sales,
                    vehicle_profit_dict=profit_dict_sales,
                    vin_dict=vin_dict_sales,
                    user_config=sales_config_override,
                    dn_records=dn_records_sales,
                    vin_to_stk_map=vin_to_stk_sales,
                    stk_to_vin_map=stk_to_vin_sales
                )
                sales_batch_token = None
                sales_rec_result = None
                if st.session_state.get("dedup_enabled", True):
                    sales_batch_token = get_module_batch_token(
                        "sales", vat_files, gl_file, stock_file, cost_file, prev_sales_files
                    )
                    hist_map_sales = HISTORY_STORE.get_module_map("sales", exclude_batch_token=sales_batch_token)
                    up_prev_sales = parse_previous_autoline_files(prev_sales_files)
                    sales_rec_result = run_dedup_and_reconcile(
                        rows_sales, hist_map_sales, up_prev_sales, include_changed=inc_changed_sales
                    )
                    rows_sales = sales_rec_result["kept_rows"]
                    stats_sales, preview_sales = recompute_sales_stats_and_preview(
                        rows_sales, sales_rec_result["kept_blk_indices"], stats_sales, preview_sales
                    )
                
            st.success("✅ ประมวลผลข้อมูลฝ่ายขายสำเร็จเรียบร้อย!")
            if sales_rec_result is not None:
                auto_commit_to_history_if_enabled("sales", sales_rec_result, sales_batch_token)
                render_reconcile_audit_panel("sales", sales_rec_result, now_str, sales_batch_token)
            
            # -----------------------------------------------------------------
            # 5. KPI SUMMARY METRICS
            # -----------------------------------------------------------------
            st.markdown("### 📊 สรุปข้อมูลธุรกรรมฝ่ายขาย (Vehicle Sales Summary)")
            skpi1, skpi2, skpi3, skpi4, skpi5 = st.columns(5)
            skpi1.metric("จำนวนบิลที่แปลง (Invoices)", f"{stats_sales['total_invoices']:,} ฉบับ")
            skpi2.metric("จำนวนรายการบัญชี (Lines)", f"{len(rows_sales):,} บรรทัด")
            
            cogs_delta = f"ต้นทุน {stats_sales['total_vehicle_cost']:,.2f} ฿ ({stats_sales['matched_cost_count']} คัน)" if stats_sales['matched_cost_count'] > 0 else None
            skpi3.metric("ยอดรวมเดบิต (Total Debit)", f"{stats_sales['total_debit']:,.2f} ฿", delta=cogs_delta)
            skpi4.metric("ยอดรวมภาษี (Total Tax)", f"{stats_sales['total_tax']:,.2f} ฿")
            
            miss_count = stats_sales.get("missing_count", 0)
            skpi5.metric(
                "เอกสารข้อมูลไม่ครบ", 
                f"{miss_count:,} ฉบับ", 
                delta=None if miss_count == 0 else f"{miss_count} ฉบับที่ต้องติดตาม",
                delta_color="inverse"
            )
            
            # Branch Breakdown Cards
            by_branch = stats_sales.get("by_branch", {})
            if len(by_branch) > 1:
                st.markdown("#### 🏢 จำแนกยอดตามสาขา (Branch Breakdown)")
                branch_cols = st.columns(len(by_branch))
                for idx_b, (b_code, b_data) in enumerate(sorted(by_branch.items())):
                    with branch_cols[idx_b]:
                        b_name = "สำนักงานใหญ่" if b_code == "0001" else ("เกษตรนวมินทร์" if b_code == "0002" else f"สาขา {b_code}")
                        st.info(
                            f"**🏢 สาขา {b_code} ({b_name})**\n"
                            f"- จำนวนบิล: **{b_data['total_invoices']:,}** ฉบับ\n"
                            f"- ยอดเดบิต: **{b_data['total_debit']:,.2f}** ฿\n"
                            f"- ภาษีขาย: **{b_data['total_tax']:,.2f}** ฿\n"
                            f"- ต้นทุนรถ: **{b_data['total_vehicle_cost']:,.2f}** ฿ ({b_data['matched_cost_count']} คัน)"
                        )
            
            # Category Breakdown
            st.markdown("### 🚗 จำแนกยอดตามหมวดหมู่ธุรกรรม")
            cat_df = pd.DataFrame([
                {
                    "หมวดหมู่ธุรกรรม (Category)": k,
                    "จำนวนรายการ (Items)": stats_sales["category_counts"].get(k, 0),
                    "มูลค่าก่อนภาษี (Net Amount ฿)": f"{stats_sales['category_values'].get(k, 0.0):,.2f}"
                }
                for k in stats_sales["category_counts"]
            ])
            st.dataframe(cat_df, use_container_width=True, hide_index=True)
            
            now_str_sales_dl = now_str
            
            # -----------------------------------------------------------------
            # 6. MISSING DATA TRACKER / AUDIT REPORT
            # -----------------------------------------------------------------
            st.markdown("---")
            st.subheader("📋 รายงานตรวจสอบข้อมูลตกหล่น (Missing Data Audit Report)")
            
            if miss_count > 0:
                st.warning(
                    f"⚠️ พบเอกสารที่มีข้อมูลตกหล่น/ไม่ครบถ้วนทั้งหมด **{miss_count} ฉบับ** "
                    f"(ท่านสามารถตรวจสอบเลขที่บิลและรายการที่ตกหล่นด้านล่าง เพื่อนำไปค้นหาหรือปรับแก้ในไฟล์ผลลัพธ์ได้อย่างแม่นยำ)"
                )
                
                # Excel download buffer for missing data report
                missing_excel_buffer = BytesIO()
                with pd.ExcelWriter(missing_excel_buffer, engine="openpyxl") as writer:
                    stats_sales["missing_df"].to_excel(writer, index=False, sheet_name="Missing_Invoices")
                missing_excel_buffer.seek(0)
                
                col_mis1, col_mis2, col_mis3 = st.columns([2, 1, 1])
                with col_mis1:
                    st.download_button(
                        label=f"📥 ดาวน์โหลดรายงานข้อมูลตกหล่น (Missing_Data_Report_{now_str}.xlsx)",
                        data=missing_excel_buffer,
                        file_name=f"Missing_Data_Report_{now_str}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_missing_data_excel",
                        use_container_width=True
                    )
                with col_mis2:
                    grp_filter = st.selectbox(
                        "กรองกลุ่มเอกสาร", 
                        ["ทั้งหมด (All)", "0XD (เงินจอง/ป้าย/อุปกรณ์)", "0XWG (ขายรถยนต์)"], 
                        key="mis_grp_filter"
                    )
                with col_mis3:
                    f_branch_opts = ["ทุกสาขา (All)"] + [f"สาขา {b}" for b in sorted(by_branch.keys())]
                    b_mis_filter = st.selectbox("กรองสาขา", f_branch_opts, key="mis_branch_filter")
                    
                disp_mis_df = stats_sales["missing_df"].copy()
                if grp_filter.startswith("0XD"):
                    disp_mis_df = disp_mis_df[disp_mis_df["Group"] == "0XD"]
                elif grp_filter.startswith("0XWG"):
                    disp_mis_df = disp_mis_df[disp_mis_df["Group"] == "0XWG"]
                    
                if b_mis_filter != "ทุกสาขา (All)":
                    b_target = b_mis_filter.split()[1]
                    disp_mis_df = disp_mis_df[disp_mis_df["Branch"] == b_target]
                    
                st.dataframe(disp_mis_df, use_container_width=True, height=280)
            else:
                st.success("🎉 สมบูรณ์แบบ! ไม่พบเอกสารที่มีข้อมูลตกหล่น ข้อมูลครบถ้วน 100%")
                
            # -----------------------------------------------------------------
            # 7. DOWNLOAD BUTTONS (BY INVOICE TYPE 0XD / 0XWG, ALL COMBINED, BY BRANCH)
            # -----------------------------------------------------------------
            st.markdown("---")
            st.subheader("📥 ดาวน์โหลดไฟล์สำหรับ Autoline (Sales Import Files)")
            st.caption("เลือกรูปแบบการดาวน์โหลดที่ต้องการ: แยกตามประเภทบิล (0XD vs 0XWG), รวมทั้งหมด, หรือแยกตามรายสาขา (แต่ละไฟล์รันเลข Batch เริ่มจาก 1 ใหม่โดยอัตโนมัติ)")
            
            dl_choice = st.radio(
                "เลือกรูปแบบการดาวน์โหลด (Download Format):",
                [
                    "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)",
                    "🏢 แยกตามสาขา Autoline (0001 / 0002)",
                    "📑 แยกตามประเภทบิล (0XD / 0XWG / 0XDN)",
                    "📑 ดาวน์โหลดเฉพาะ Invoice DN (Debit Note)",
                    "📦 รวมทั้งหมด (Combined All Invoices)"
                ],
                horizontal=True,
                key="sales_dl_format_choice"
            )
            
            by_dt = stats_sales.get("by_doc_type", {})
            
            # OPTION: DEALERPRO 5 BRANCHES
            if dl_choice == "🏬 แยกตามสาขา DealerPro ทั้ง 5 (Branch 01, 02, 03, 04, 05)":
                st.markdown("#### แยกไฟล์ตามรหัสสาขา DealerPro ทั้ง 5 (อ้างอิงผ่านเลข Invoice 01, 02, 03, 04, 05)")
                st.caption("แบ่งไฟล์ตามรหัสสาขา DealerPro ทั้ง 5 (01..., 02..., 03..., 04..., 05...) พร้อมรันเลข Batch เริ่มจาก 1 ในแต่ละไฟล์โดยอัตโนมัติ")
                dp_sales_branches = split_rows_by_dealerpro_branch(rows_sales)
                target_pfxs = ["01", "02", "03", "04", "05"]
                all_pfxs = sorted(set(target_pfxs).union(set(dp_sales_branches.keys())))
                
                cols_dp = st.columns(len(all_pfxs) + 1)
                dp_excels = {}
                
                for idx_p, pfx in enumerate(all_pfxs):
                    p_data = dp_sales_branches.get(pfx, {"rows": [], "total_documents": 0})
                    p_count = p_data["total_documents"]
                    with cols_dp[idx_p]:
                        if p_count > 0:
                            p_excel = generate_output_excel(template_path, p_data["rows"])
                            dp_excels[pfx] = p_excel
                            st.download_button(
                                label=f"🏬 สาขา {pfx}\n({p_count:,} ฉบับ)",
                                data=p_excel,
                                file_name=f"Autoline_Import_SALES_BRANCH_{pfx}_{now_str}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"dl_sales_dp_{pfx}",
                                use_container_width=True,
                                **get_download_log_kwargs("sales", p_data["rows"], sales_batch_token),
                            )
                        else:
                            st.button(f"🏬 สาขา {pfx}\n(ไม่มีข้อมูล)", disabled=True, use_container_width=True, key=f"dis_sales_dp_{pfx}")
                            
                if dp_excels:
                    import zipfile
                    dp_zip_buf = BytesIO()
                    zip_sales_dp_rows = []
                    with zipfile.ZipFile(dp_zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for pfx, p_excel in dp_excels.items():
                            zf.writestr(f"Autoline_Import_SALES_BRANCH_{pfx}_{now_str}.xlsx", p_excel.getvalue())
                            zip_sales_dp_rows.extend(dp_sales_branches[pfx]["rows"])
                    dp_zip_buf.seek(0)
                    with cols_dp[-1]:
                        st.download_button(
                            label=f"🗂️ ดาวน์โหลด ZIP\n(รวม 5 สาขา DealerPro)",
                            data=dp_zip_buf,
                            file_name=f"Autoline_Import_SALES_DEALERPRO_5BRANCHES_{now_str}.zip",
                            mime="application/zip",
                            key="dl_sales_dp_zip",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", zip_sales_dp_rows, sales_batch_token),
                        )

            # OPTION 1: SEPARATED BY INVOICE TYPE (0XD / 0XWG / 0XDN)
            elif dl_choice == "📑 แยกตามประเภทบิล (0XD / 0XWG / 0XDN)":
                col_dt1, col_dt2, col_dt3 = st.columns(3)
                dt_0xd = by_dt.get("0XD")
                dt_0xwg = by_dt.get("0XWG")
                dt_0xdn = by_dt.get("0XDN")
                
                with col_dt1:
                    st.markdown("#### 1. บิลกลุ่ม 0XD (เงินจอง / มัดจำป้ายแดง / คอมไฟแนนซ์)")
                    if dt_0xd:
                        st.info(
                            f"- จำนวนบิล: **{dt_0xd['total_invoices']:,}** ฉบับ (Batch 1 - {dt_0xd['total_batches']:,})\n"
                            f"- จำนวนแถว: **{len(dt_0xd['rows']):,}** บรรทัด\n"
                            f"- ยอดเดบิตรวม: **{dt_0xd['total_debit']:,.2f}** ฿\n"
                            f"- ภาษีขาย: **{dt_0xd['total_tax']:,.2f}** ฿"
                        )
                        excel_0xd = generate_output_excel(template_path, dt_0xd["rows"])
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดไฟล์ 0XD ({dt_0xd['total_invoices']:,} ฉบับ)",
                            data=excel_0xd,
                            file_name=f"Autoline_Import_SALES_0XD_{now_str}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="dl_sales_0xd_btn",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", dt_0xd["rows"], sales_batch_token),
                        )
                    else:
                        st.warning("ไม่พบเอกสารกลุ่ม 0XD")
                        
                with col_dt2:
                    st.markdown("#### 2. บิลกลุ่ม 0XWG (ขายรถยนต์ / ใบลดหนี้ พร้อมต้นทุน COGS)")
                    if dt_0xwg:
                        st.info(
                            f"- จำนวนบิล: **{dt_0xwg['total_invoices']:,}** ฉบับ (Batch 1 - {dt_0xwg['total_batches']:,})\n"
                            f"- จำนวนแถว: **{len(dt_0xwg['rows']):,}** บรรทัด\n"
                            f"- ยอดเดบิตรวม: **{dt_0xwg['total_debit']:,.2f}** ฿\n"
                            f"- ต้นทุนรถยนต์: **{dt_0xwg['total_vehicle_cost']:,.2f}** ฿ ({dt_0xwg['matched_cost_count']} คัน)"
                        )
                        excel_0xwg = generate_output_excel(template_path, dt_0xwg["rows"])
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดไฟล์ 0XWG ({dt_0xwg['total_invoices']:,} ฉบับ)",
                            data=excel_0xwg,
                            file_name=f"Autoline_Import_SALES_0XWG_{now_str}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="dl_sales_0xwg_btn",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", dt_0xwg["rows"], sales_batch_token),
                        )
                    else:
                        st.warning("ไม่พบเอกสารกลุ่ม 0XWG")
                        
                with col_dt3:
                    st.markdown("#### 3. บิลกลุ่ม 0XDN (ใบตั้งหนี้ส่งมอบรถ / เงินดาวน์ / อุปกรณ์ / งวดแรก)")
                    if dt_0xdn:
                        st.info(
                            f"- จำนวนบิล: **{dt_0xdn['total_invoices']:,}** ฉบับ (Batch 1 - {dt_0xdn['total_batches']:,})\n"
                            f"- จำนวนแถว: **{len(dt_0xdn['rows']):,}** บรรทัด\n"
                            f"- ยอดเดบิตรวม: **{dt_0xdn['total_debit']:,.2f}** ฿\n"
                            f"- ยอดเครดิตรวม: **{dt_0xdn['total_credit']:,.2f}** ฿"
                        )
                        excel_0xdn = generate_output_excel(template_path, dt_0xdn["rows"])
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดไฟล์ 0XDN ({dt_0xdn['total_invoices']:,} ฉบับ)",
                            data=excel_0xdn,
                            file_name=f"Autoline_Import_SALES_0XDN_{now_str}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="dl_sales_0xdn_btn",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", dt_0xdn["rows"], sales_batch_token),
                        )
                    else:
                        st.warning("ไม่พบเอกสารกลุ่ม 0XDN")
                        
                if any([dt_0xd, dt_0xwg, dt_0xdn]):
                    import zipfile
                    zip_dt_buffer = BytesIO()
                    zip_dt_rows = []
                    with zipfile.ZipFile(zip_dt_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                        if dt_0xd:
                            zf.writestr(f"Autoline_Import_SALES_0XD_{now_str}.xlsx", excel_0xd.getvalue())
                            zip_dt_rows.extend(dt_0xd["rows"])
                        if dt_0xwg:
                            zf.writestr(f"Autoline_Import_SALES_0XWG_{now_str}.xlsx", excel_0xwg.getvalue())
                            zip_dt_rows.extend(dt_0xwg["rows"])
                        if dt_0xdn:
                            zf.writestr(f"Autoline_Import_SALES_0XDN_{now_str}.xlsx", excel_0xdn.getvalue())
                            zip_dt_rows.extend(dt_0xdn["rows"])
                    zip_dt_buffer.seek(0)
                    st.download_button(
                        label=f"📦 ดาวน์โหลดรวมทุกประเภทบิล (0XD + 0XWG + 0XDN ใน ZIP เดียว)",
                        data=zip_dt_buffer,
                        file_name=f"Autoline_Import_SALES_BY_DOC_TYPE_{now_str}.zip",
                        mime="application/zip",
                        key="dl_sales_dt_zip_btn",
                        **get_download_log_kwargs("sales", zip_dt_rows, sales_batch_token),
                    )

            # OPTION: DEDICATED DN DOWNLOAD
            elif dl_choice == "📑 ดาวน์โหลดเฉพาะ Invoice DN (Debit Note)":
                dt_0xdn = by_dt.get("0XDN")
                if dt_0xdn:
                    st.markdown("#### 📑 ข้อมูลเอกสาร Invoice DN (Debit Note ที่ไม่ถูกยกเลิกด้วย DNC)")
                    st.caption("แปลงข้อมูลจากบัญชีแยกประเภท (GL) เข้าสู่ 8 ผังบัญชี Autoline: 21931002 (เงินดาวน์ / หักเงินจอง), 21931003 (มัดจำป้ายแดง), 21700007 (หักค่าเทรดอิน), 21931101 (อุปกรณ์ตกแต่ง), 21931009 (ค่างวดแรก), 21931007 (ประกันสินเชื่อ), 21931006 (จดทะเบียน), 21931099 (อย่างอื่น)")
                    
                    st.info(
                        f"📊 **สรุปข้อมูล DN**: จำนวน **{dt_0xdn['total_invoices']:,}** ฉบับ (Batch 1 - {dt_0xdn['total_batches']:,}) | "
                        f"จำนวนแถว **{len(dt_0xdn['rows']):,}** บรรทัด | "
                        f"ยอดเดบิต/เครดิตสมดุล **{dt_0xdn['total_debit']:,.2f}** บาท"
                    )
                    
                    excel_0xdn = generate_output_excel(template_path, dt_0xdn["rows"])
                    col_dn_main, col_dn_zip = st.columns(2)
                    with col_dn_main:
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดไฟล์ DN รวมทุกสาขา ({dt_0xdn['total_invoices']:,} ฉบับ)",
                            data=excel_0xdn,
                            file_name=f"Autoline_Import_SALES_0XDN_ALL_{now_str}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="dl_sales_0xdn_only_btn",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", dt_0xdn["rows"], sales_batch_token),
                        )
                        
                    st.markdown("##### หรือดาวน์โหลด DN แยกตามสาขา DealerPro ทั้ง 5:")
                    dp_dn_branches = split_rows_by_dealerpro_branch(dt_0xdn["rows"])
                    cols_dp_dn = st.columns(6)
                    dn_branch_excels = {}
                    for idx_b, b_code in enumerate(["01", "02", "03", "04", "05"]):
                        b_info = dp_dn_branches.get(b_code, {"rows": [], "total_documents": 0})
                        with cols_dp_dn[idx_b]:
                            if b_info["total_documents"] > 0:
                                b_excel = generate_output_excel(template_path, b_info["rows"])
                                dn_branch_excels[b_code] = b_excel
                                st.download_button(
                                    label=f"🏬 DN สาขา {b_code}\n({b_info['total_documents']:,} ฉบับ)",
                                    data=b_excel,
                                    file_name=f"Autoline_Import_SALES_0XDN_BRANCH_{b_code}_{now_str}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key=f"dl_dn_b_{b_code}",
                                    use_container_width=True,
                                    **get_download_log_kwargs("sales", b_info["rows"], sales_batch_token),
                                )
                            else:
                                st.button(f"🏬 DN สาขา {b_code}\n(ไม่มีข้อมูล)", disabled=True, use_container_width=True, key=f"dis_dn_b_{b_code}")
                                
                    if dn_branch_excels:
                        import zipfile
                        dn_zip_buf = BytesIO()
                        zip_dn_rows = []
                        with zipfile.ZipFile(dn_zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                            for b_c, b_ex in dn_branch_excels.items():
                                zf.writestr(f"Autoline_Import_SALES_0XDN_BRANCH_{b_c}_{now_str}.xlsx", b_ex.getvalue())
                                zip_dn_rows.extend(dp_dn_branches[b_c]["rows"])
                        dn_zip_buf.seek(0)
                        with cols_dp_dn[5]:
                            st.download_button(
                                label=f"🗂️ ดาวน์โหลด ZIP\n(DN 5 สาขา DealerPro)",
                                data=dn_zip_buf,
                                file_name=f"Autoline_Import_SALES_0XDN_5BRANCHES_{now_str}.zip",
                                mime="application/zip",
                                key="dl_dn_zip_btn",
                                use_container_width=True,
                                **get_download_log_kwargs("sales", zip_dn_rows, sales_batch_token),
                            )
                else:
                    st.warning("ไม่พบเอกสารประเภท DN ในไฟล์บัญชีแยกประเภท")

            # OPTION 2: COMBINED ALL INVOICES
            elif dl_choice == "📦 รวมทั้งหมด (Combined All Invoices)":
                st.markdown("#### รวมทุกเอกสารทุกสาขาในไฟล์เดียว (Combined All Invoices)")
                st.info(
                    f"- จำนวนบิลทั้งหมด: **{stats_sales['total_invoices']:,}** ฉบับ (Batch 1 - {stats_sales['total_batches']:,})\n"
                    f"- จำนวนแถวทั้งหมด: **{len(rows_sales):,}** บรรทัด\n"
                    f"- ยอดเดบิตรวม: **{stats_sales['total_debit']:,.2f}** ฿\n"
                    f"- ต้นทุนรถยนต์รวม: **{stats_sales['total_vehicle_cost']:,.2f}** ฿ ({stats_sales['matched_cost_count']} คัน)"
                )
                if stats_sales["total_invoices"] > 0:
                    excel_combined = generate_output_excel(template_path, rows_sales)
                    st.download_button(
                        label=f"⬇️ ดาวน์โหลด Autoline_Import_SALES_ALL_COMBINED_{now_str}.xlsx ({stats_sales['total_invoices']:,} ฉบับ)",
                        data=excel_combined,
                        file_name=f"Autoline_Import_SALES_ALL_COMBINED_{now_str}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_sales_all_combined_btn",
                        use_container_width=True,
                        **get_download_log_kwargs("sales", rows_sales, sales_batch_token),
                    )
                else:
                    st.button("📦 ไม่มีเอกสารใหม่ให้ดาวน์โหลด", disabled=True, use_container_width=True, key="dis_sales_all_combined_btn")

            # OPTION 3: SEPARATED BY BRANCH
            else:
                st.markdown("#### แยกไฟล์ตามรหัสสาขา (Branch 0001 & 0002)")
                if len(by_branch) > 1:
                    col_btns = st.columns(len(by_branch) + 1)
                    branch_excels = {}
                    for idx_b, (b_code, b_data) in enumerate(sorted(by_branch.items())):
                        b_name = "สำนักงานใหญ่" if b_code == "0001" else ("เกษตรนวมินทร์" if b_code == "0002" else f"สาขา {b_code}")
                        b_excel = generate_output_excel(template_path, b_data["rows"])
                        branch_excels[b_code] = b_excel
                        with col_btns[idx_b]:
                            st.download_button(
                                label=f"⬇️ โหลดไฟล์ สาขา {b_code}\n({b_name}: {b_data['total_invoices']:,} ฉบับ)",
                                data=b_excel,
                                file_name=f"Autoline_Import_SALES_BRANCH{b_code}_{now_str}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"dl_branch_{b_code}",
                                use_container_width=True,
                                **get_download_log_kwargs("sales", b_data["rows"], sales_batch_token),
                            )
                            
                    import zipfile
                    zip_buffer = BytesIO()
                    zip_ab_sales_rows = []
                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                        for b_code, b_excel in branch_excels.items():
                            zf.writestr(f"Autoline_Import_SALES_BRANCH{b_code}_{now_str}.xlsx", b_excel.getvalue())
                            zip_ab_sales_rows.extend(by_branch[b_code]["rows"])
                    zip_buffer.seek(0)
                    
                    with col_btns[-1]:
                        st.download_button(
                            label=f"📦 ดาวน์โหลดทุกสาขา (ZIP)\n({len(by_branch)} ไฟล์สาขา)",
                            data=zip_buffer,
                            file_name=f"Autoline_Import_SALES_ALL_BRANCHES_{now_str}.zip",
                            mime="application/zip",
                            key="dl_sales_zip",
                            use_container_width=True,
                            **get_download_log_kwargs("sales", zip_ab_sales_rows, sales_batch_token),
                        )
                elif len(by_branch) == 1:
                    b_code = list(by_branch.keys())[0]
                    b_data = by_branch[b_code]
                    b_name = "สำนักงานใหญ่" if b_code == "0001" else ("เกษตรนวมินทร์" if b_code == "0002" else f"สาขา {b_code}")
                    excel_sales_output = generate_output_excel(template_path, b_data["rows"])
                    st.download_button(
                        label=f"⬇️ ดาวน์โหลด Autoline_Import_SALES_BRANCH{b_code}.xlsx ({b_name}: {b_data['total_invoices']:,} ฉบับ)",
                        data=excel_sales_output,
                        file_name=f"Autoline_Import_SALES_BRANCH{b_code}_{now_str}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_branch_{b_code}_single",
                        use_container_width=True,
                        **get_download_log_kwargs("sales", b_data["rows"], sales_batch_token),
                    )
                else:
                    st.button("📦 ไม่มีเอกสารใหม่ให้ดาวน์โหลด", disabled=True, use_container_width=True, key="dis_branch_single_empty")
                    
            # -----------------------------------------------------------------
            # 8. DATA PREVIEW TABLE WITH SEARCH & FILTERS
            # -----------------------------------------------------------------
            st.markdown("### 🔍 ตรวจสอบรายการเอกสาร (Sales Data Preview)")
            col_p1, col_p2, col_p3 = st.columns([2, 1, 1])
            with col_p1:
                search_sales_kw = st.text_input(
                    "ค้นหาเอกสารฝ่ายขาย (เลขที่บิล, ชื่อลูกค้า, เลขสต๊อก, VIN หรือหมวดหมู่)",
                    placeholder="เช่น 01WG26020001, N001960, 01D26010001, เงินจอง, ธนาคาร, X0003",
                    key="sales_search"
                )
            with col_p2:
                branch_options = ["ทุกสาขา (All Branches)"] + [
                    f"สาขา {b} ({'สำนักงานใหญ่' if b == '0001' else ('เกษตรนวมินทร์' if b == '0002' else b)})"
                    for b in sorted(by_branch.keys())
                ]
                sel_branch = st.selectbox("กรองตามสาขา", branch_options, key="sales_branch_filter")
            with col_p3:
                sel_group = st.selectbox(
                    "กรองตามกลุ่มบิล", 
                    ["ทั้งหมด (All Groups)", "กลุ่ม 0XD (เงินจอง/ป้าย/อุปกรณ์)", "กลุ่ม 0XWG (ขายรถยนต์)"], 
                    key="sales_group_filter"
                )
                
            display_sales_df = preview_sales.copy()
            if not display_sales_df.empty:
                if sel_branch != "ทุกสาขา (All Branches)":
                    b_target = sel_branch.split()[1]
                    display_sales_df = display_sales_df[display_sales_df["Branch"] == b_target]
                    
                if sel_group.startswith("กลุ่ม 0XD"):
                    display_sales_df = display_sales_df[display_sales_df["Invoice"].astype(str).str.contains(r'^\d{2}D', regex=True)]
                elif sel_group.startswith("กลุ่ม 0XWG"):
                    display_sales_df = display_sales_df[display_sales_df["Invoice"].astype(str).str.contains(r'^\d{2}WG', regex=True)]
                    
                if search_sales_kw.strip():
                    skw = search_sales_kw.strip().lower()
                    smask = (
                        display_sales_df["Invoice"].astype(str).str.lower().str.contains(skw, na=False) |
                        display_sales_df["Customer"].astype(str).str.lower().str.contains(skw, na=False) |
                        display_sales_df["Category"].astype(str).str.lower().str.contains(skw, na=False) |
                        display_sales_df["Subaccount"].astype(str).str.lower().str.contains(skw, na=False) |
                        display_sales_df["Stock No"].astype(str).str.lower().str.contains(skw, na=False) |
                        display_sales_df["VIN"].astype(str).str.lower().str.contains(skw, na=False)
                    )
                    display_sales_df = display_sales_df[smask]
                st.dataframe(display_sales_df, use_container_width=True, height=450)
            else:
                st.info("ไม่มีรายการใหม่ค้าง Export ในรอบนี้")
            
        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดในการประมวลผลฝ่ายขาย: {str(e)}")
            import traceback
            st.code(traceback.format_exc())
    else:
        # Clear feedback for missing mandatory files
        missing_m = []
        if not vat_files:
            missing_m.append("1. รายงานภาษีขาย (Sales VAT Report)")
        if not gl_file:
            missing_m.append("2. บัญชีแยกประเภททุกหมวด (All Category GL Report)")
            
        st.info(
            "💡 กรุณาอัปโหลด **ไฟล์จำเป็น (Mandatory Inputs)** ทั้ง 2 ไฟล์ด้านบนเพื่อเริ่มต้นแปลงข้อมูลฝ่ายขาย:\n" +
            "\n".join([f"- {m}" for m in missing_m])
        )

