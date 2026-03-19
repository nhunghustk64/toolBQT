# ============================================================
# TOOL BÁO GIÁ ỐNG GIÓ & PHỤ KIỆN v8.0 — Streamlit Web App
# ============================================================
import re, time, math, io, warnings
from collections import defaultdict

import pandas as pd
import requests
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

warnings.filterwarnings("ignore")

# ─── CẤU HÌNH ──────────────────────────────────────────────
PROXY_URL = "https://script.google.com/macros/s/AKfycbyCBJvcrgJDKetmC5Y5CfFBm0wnGLWlD1GiAegeRBRyQJqCnI5-thhJl1-yqMSn4UgJog/exec"

SHEET_CONFIG = {
    "Van FD": {
        "sheet":  "Van FD",
        "inputs": {"W": "R3", "H": "S3", "heso_LN": "R4", "EI": "R5"},
        "output": "R15",
    },
    "Van MFD-Benimo": {
        "sheet":  "Van MFD Benimo",
        "inputs": {
            "W": "V11", "H": "W11",
            "heso_LN_than": "V6", "heso_LN_DC": "V7",
            "EI": "V12", "so_DC": "V13", "loai_DC": "V14",
        },
        "output": "V17",
    },
    "Van MFD-Meiformer": {
        "sheet":  "Van MFD Meiformer",
        "inputs": {
            "W": "V11", "H": "W11",
            "heso_LN_than": "V6", "heso_LN_DC": "V7",
            "EI": "V12", "so_DC": "V13", "loai_DC": "V14",
        },
        "output": "V17",
    },
    "Van VCD tay gạt": {
        "sheet":  "Van VCD tay gạt",
        "inputs": {"W": "P14", "H": "Q14", "heso_LN": "P15"},
        "output": "P19",
    },
    "Van 1 chiều NRD": {
        "sheet":  "Van 1 chiều NRD",
        "inputs": {"W": "O14", "H": "P14", "heso_LN": "O15"},
        "output": "O19",
    },
    "Van xả áp": {
        "sheet":  "Van xả áp",
        "inputs": {"W": "P19", "H": "Q19", "heso_LN": "P20"},
        "output": "P24",
    },
    "Cửa gió nan bầu dục": {
        "sheet":   "Cửa gió 1 lớp nan bầu dục",
        "inputs":  {"W": "O12", "H": "P12", "heso_LN": "O13", "ghi_chu": "O14"},
        "output":  "O17",
    },
    "Cửa gió nan T": {
        "sheet":  "Cửa gió nan T",
        "inputs": {"W": "M12", "H": "N12", "heso_LN": "M13", "ghi_chu": "M14"},
        "output": "M17",
    },
    "Cửa gió nan Z": {
        "sheet":  "Cửa gió nan Z",
        "inputs": {"W": "M10", "H": "N10", "heso_LN": "M11", "ghi_chu": "M12"},
        "output": "M15",
    },
}

DEFAULT_HESO = {
    "Van FD":              1.2,
    "Van MFD-Benimo":      {"than": 1.2, "dc": 1.15},
    "Van MFD-Meiformer":   {"than": 1.2, "dc": 1.15},
    "Van VCD tay gạt":     1.3,
    "Van 1 chiều NRD":     1.2,
    "Van xả áp":           1.2,
    "Cửa gió nan bầu dục": 1.3,
    "Cửa gió nan T":       1.3,
    "Cửa gió nan Z":       1.3,
}

PRODUCT_PATTERNS = [
    ('Van MFD', [
        r'van chặn lửa.*m[sf]?[sf]?d', r'van chặn khói lửa.*m[sf]?[sf]?d',
        r'van ngăn cháy.*m[sf]?[sf]?d', r'van ngăn khói.*m[sf]?[sf]?d',
        r'van.*mô tơ.*\bmfd\b', r'van.*điện.*\bmfd\b', r'van m[sf]?[sf]?d',
        r'\bmfd\b', r'm[sf]fd', r'msfd', r'mfsd',
    ]),
    ('Van FD', [r'van ngăn cháy.*\bfd\b', r'van chặn lửa.*\bfd\b', r'van fd',
                r'\bfd\b(?!.*m[sf])']),
    ('Tiêu âm', [r'bộ tiêu âm', r'^\s*tiêu âm\s*$', r'^\s*tiêu âm\s+\d']),
    ('Ống gió thẳng', [r'ống gió.*\d+\s*[x×]\s*\d+', r'ống gió cấp', r'ống gió thải',
                       r'ống gió hồi', r'ống gió thẳng', r'ống gió kt', r'ống thẳng']),
    ('Ống gió bịt đầu', [r'bịt đầu', r'bịt 1 đầu']),
    ('Ống tròn', [r'ống gió tròn', r'ống tròn', r'ống\s*d\d+', r'ø\d+.*l\d+',
                  r'kt\s*\d+\s*[dø]', r'kt\s*[dø]\s*\d+']),
    ('Cút tròn', [r'cút tròn', r'co tròn', r'cút\s*d\s*\d+', r'co\s*d\s*\d+']),
    ('Cút', [r'\bcút\b', r'\bco\b', r'chếch']),
    ('Chân rẽ', [r'chân rẽ', r'gót giầy', r'gót giày']),
    ('Côn vuông tròn', [r'côn vuông tròn', r'chuyển vuông.*tròn']),
    ('Côn thu', [r'côn thu', r'côn\s+\d+x\d+', r'giảm']),
    ('Zét', [r'\bzét\b', r'chuyển cao độ']),
    ('Tee tròn', [r'tee tròn']),
    ('Tee', [r'\btee\b', r'chạc 3']),
    ('Hộp gió', [r'hộp gió', r'hộp cửa gió', r'\bbox\b', r'plenum',
                 r'hộp cho miệng gió', r'hộp miệng gió']),
    ('Côn đầu máy', [r'côn đầu máy', r'côn đầu cấp', r'côn đầu hồi']),
    ('Cổ bạt mềm tròn', [r'cổ bạt.*tròn', r'cổ bạt mềm.*d\d+']),
    ('Cổ bạt mềm vuông', [r'cổ bạt mềm']),
    ('Van 1 chiều NRD', [r'van 1 chiều', r'van nrd', r'\bnrd\b']),
    ('Van VCD tay gạt', [r'van vcd', r'\bvcd\b']),
    ('Van xả áp', [r'van xả áp', r'\bprd\b']),
    ('Cửa gió nan bầu dục', [r'cửa gió.*nan bầu dục', r'nan bầu dục',
                              r'miệng gió.*oag', r'miệng gió.*sag']),
    ('Cửa gió nan T', [r'cửa gió.*nan t', r'\bnan t\b']),
    ('Cửa gió nan Z', [r'cửa gió.*nan z', r'\bnan z\b']),
]

TOLE_PATTERNS  = {'Z08': r'z\s*08', 'Z12': r'z\s*12|tôn hoa sen z12',
                  'Z18': r'z\s*18', 'Z275': r'z\s*275'}
THICKNESS_PATTERNS = {'0.58mm': r'0[.,]58', '0.75mm': r'0[.,]75',
                      '0.95mm': r'0[.,]95', '1.15mm': r'1[.,]15'}
EI_PATTERNS = {'EI30':r'ei\s*30','EI45':r'ei\s*45','EI60':r'ei\s*60',
               'EI90':r'ei\s*90','EI120':r'ei\s*120','EI180':r'ei\s*180'}

DUCT_TYPES  = ['Ống gió thẳng','Ống gió bịt đầu','Ống tròn','Cút','Cút tròn','Chân rẽ',
               'Côn thu','Côn vuông tròn','Zét','Tee','Tee tròn','Hộp gió',
               'Côn đầu máy','Cổ bạt mềm tròn','Cổ bạt mềm vuông','Tiêu âm']
VALVE_TYPES = ['Van MFD','Van FD','Van 1 chiều NRD','Van VCD tay gạt','Van xả áp']
GRILLE_TYPES= ['Cửa gió nan bầu dục','Cửa gió nan T','Cửa gió nan Z']

# ─── HÀM NHẬN DIỆN ─────────────────────────────────────────
def detect_product_type(text):
    t = text.lower()
    for pt, patterns in PRODUCT_PATTERNS:
        for p in patterns:
            if re.search(p, t): return pt
    return None

def detect_tole_type(text):
    for t, p in TOLE_PATTERNS.items():
        if re.search(p, text.lower()): return t
    return None

def detect_thickness(text):
    for t, p in THICKNESS_PATTERNS.items():
        if re.search(p, text.lower()): return t
    return None

def detect_ei(text):
    for e, p in EI_PATTERNS.items():
        if re.search(p, text.lower()): return e
    return None

def extract_dimensions(text, product_type=None):
    dims = {'W':0,'H':0,'W2':0,'H2':0,'W3':0,'H3':0,'L':0,'R':0,'D':0,'angle':0,'offset':0}
    tl = text.lower()
    m = re.search(r'w\s*(\d+)\s*[x×]\s*h\s*(\d+)\s*[x×]\s*l\s*[=:]?\s*(\d+)', tl)
    if m: dims['W'],dims['H'],dims['L']=int(m.group(1)),int(m.group(2)),int(m.group(3)); return dims
    m = re.search(r'(\d+)\s*[x×]\s*(\d+)\s*[x×]\s*l\s*[=:]?\s*(\d+)', tl)
    if m: dims['W'],dims['H'],dims['L']=int(m.group(1)),int(m.group(2)),int(m.group(3)); return dims
    if product_type in ['Hộp gió']:
        m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)\s*[x×\*]\s*(\d+)', tl)
        if m: dims['W'],dims['H'],dims['L']=int(m.group(1)),int(m.group(2)),int(m.group(3)); return dims
    m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)\s*[x×\*]\s*(\d+)', tl)
    if m and product_type not in ['Tee','Chân rẽ','Côn thu']:
        dims['W'],dims['H'],dims['L']=int(m.group(1)),int(m.group(2)),int(m.group(3))
    if not dims['W']:
        m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)\s*[/\-]\s*(\d+)\s*[x×\*]\s*(\d+)\s*[/\-]\s*(\d+)\s*[x×\*]\s*(\d+)', tl)
        if m:
            dims['W'],dims['H']=int(m.group(1)),int(m.group(2))
            dims['W2'],dims['H2']=int(m.group(3)),int(m.group(4))
            dims['W3'],dims['H3']=int(m.group(5)),int(m.group(6))
    if not dims['W']:
        m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)\s*[/\-]\s*(\d+)\s*[x×\*]\s*(\d+)', tl)
        if m:
            dims['W'],dims['H']=int(m.group(1)),int(m.group(2))
            dims['W2'],dims['H2']=int(m.group(3)),int(m.group(4))
    if not dims['W']:
        m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)\s*[,\s]*l\s*[=:]?\s*(\d+)', tl)
        if m: dims['W'],dims['H'],dims['L']=int(m.group(1)),int(m.group(2)),int(m.group(3))
    if not dims['W']:
        m = re.search(r'(\d+)\s*[x×\*]\s*(\d+)', tl)
        if m: dims['W'],dims['H']=int(m.group(1)),int(m.group(2))
    m = re.search(r'(\d+)\s*[x×]\s*(\d+)\s*[/\-]\s*[dø]?\s*(\d+)', tl)
    if m and dims['W2']==0:
        dims['W'],dims['H']=int(m.group(1)),int(m.group(2)); dims['D']=int(m.group(3))
    for pat in [r'kt\s*(\d+)\s*[dø]',r'kt\s*[dø]\s*(\d+)',r'[dø]\s*(\d+)',r'(\d+)\s*[ø]']:
        m = re.search(pat, tl)
        if m and dims['D']==0:
            dims['D']=int(m.group(1))
            if dims['W']==0: dims['W']=dims['D']
            break
    if dims['L']==0:
        m = re.search(r'\bl\s*[=:]?\s*(\d+)', tl)
        if m: dims['L']=int(m.group(1))
    m = re.search(r'\br\s*[=:]?\s*(\d+)', tl)
    if m: dims['R']=int(m.group(1))
    for pat in [r'(?:co|cút|góc)\s*(\d+)', r'(\d+)\s*[°độ]']:
        m = re.search(pat, tl)
        if m:
            v=int(m.group(1))
            if 0<=v<=180: dims['angle']=v; break
    m = re.search(r'\be\s*[=:]?\s*(\d+)', tl)
    if m: dims['offset']=int(m.group(1))
    return dims

def extract_motor_count(text):
    m = re.search(r'(\d+)\s*(động cơ|đc|motor|đ/c|dc)', text.lower())
    return int(m.group(1)) if m else 1

def extract_note(text):
    t = text.lower()
    if any(x in t for x in ['kèm llb','+ llb','lưới lọc bụi','kèm lưới lọc']): return 'Kèm LLB'
    if any(x in t for x in ['kèm obd','+ obd','van obd','kèm van obd']): return 'Kèm van OBD'
    if any(x in t for x in ['kèm lcct','+ lcct','lcct inox','lcct 304','lưới chắn côn trùng','kèm lưới chắn']): return 'Kèm LCCT'
    return ''

def to_float(val, default=0):
    if not val: return default
    try: return float(str(val).replace(',', '.'))
    except: return default

# ─── PROXY CALL (thay Google Sheets API) ───────────────────
_price_cache = {}

def call_proxy(sheet_name, updates, output_cell):
    try:
        resp = requests.post(PROXY_URL, json={
            "sheetName": sheet_name,
            "updates": updates,
            "outputCell": output_cell
        }, timeout=30)
        data = resp.json()
        if data.get("ok"):
            return float(data.get("price", 0)), ""
        return 0.0, data.get("error", "Proxy lỗi không rõ")
    except Exception as e:
        return 0.0, f"Lỗi kết nối proxy: {str(e)[:100]}"

def _pick_heso(config_key, profit_rates):
    default = DEFAULT_HESO.get(config_key, 1.3)
    if isinstance(default, dict): return default
    if config_key in profit_rates: return profit_rates[config_key]
    for k, v in profit_rates.items():
        if k in config_key or config_key in k: return v
    return default

def get_price_from_sheets(item, profit_rates, mfd_config):
    pt         = item["product_type"]
    dims       = item["dimensions"]
    W, H       = dims.get("W",0), dims.get("H",0)
    EI         = item.get("ei") or ""
    motor_count= item.get("motor_count", 1)
    note       = item.get("note","") or ""
    note_lower = note.lower()
    brand      = mfd_config.get("brand","Benimo") if pt=="Van MFD" else ""

    ck = (pt, W, H, EI, note, motor_count, item.get("loai_dc_raw",""), brand)
    if ck in _price_cache:
        cp, cw = _price_cache[ck]
        return cp, (cw+" [cache]").strip()

    if W==0 or H==0:
        return 0.0, "Thiếu W hoặc H"

    warn_parts = []

    if pt=="Van MFD":
        config_key = f"Van MFD-{brand}"
        sheet_name = SHEET_CONFIG.get(config_key,{}).get("sheet")
    else:
        config_key = pt
        sheet_name = SHEET_CONFIG.get(pt,{}).get("sheet")

    if not sheet_name:
        return 0.0, f"Không tìm thấy cấu hình sheet cho '{pt}'"
    cfg = SHEET_CONFIG.get(config_key)
    if not cfg:
        return 0.0, f"Chưa cấu hình cho '{config_key}'"

    updates = {}
    if pt=="Van FD":
        if not EI: EI="EI60"; warn_parts.append("Tạm tính EI60")
        heso = _pick_heso(config_key, profit_rates)
        updates = {cfg["inputs"]["W"]:W, cfg["inputs"]["H"]:H,
                   cfg["inputs"]["heso_LN"]:heso, cfg["inputs"]["EI"]:EI}

    elif pt=="Van MFD":
        if not EI: EI="EI60"; warn_parts.append("Tạm tính EI60")
        heso_d    = _pick_heso(config_key, profit_rates)
        heso_than = mfd_config.get("body_profit",  heso_d["than"])
        heso_dc   = mfd_config.get("motor_profit", heso_d["dc"])
        loai_dc_raw = item.get("loai_dc_raw","").upper().strip()
        VALID_DC = {"Benimo":["4N","9N"],"Meiformer":["5N","10N"]}
        valid_types = VALID_DC.get(brand,["4N","9N"])
        if loai_dc_raw in valid_types:
            loai_dc = loai_dc_raw
        elif loai_dc_raw:
            loai_dc = valid_types[-1]; warn_parts.append(f"Loại ĐC sai → dùng {loai_dc}")
        else:
            loai_dc = ("4N" if "4n" in note_lower else "9N") if brand=="Benimo" else ("5N" if "5n" in note_lower else "10N")
        updates = {cfg["inputs"]["W"]:W, cfg["inputs"]["H"]:H,
                   cfg["inputs"]["heso_LN_than"]:heso_than, cfg["inputs"]["heso_LN_DC"]:heso_dc,
                   cfg["inputs"]["EI"]:EI, cfg["inputs"]["so_DC"]:motor_count,
                   cfg["inputs"]["loai_DC"]:loai_dc}

    elif pt in ("Van VCD tay gạt","Van 1 chiều NRD","Van xả áp"):
        heso = _pick_heso(config_key, profit_rates)
        updates = {cfg["inputs"]["W"]:W, cfg["inputs"]["H"]:H, cfg["inputs"]["heso_LN"]:heso}

    elif pt in ("Cửa gió nan bầu dục","Cửa gió nan T","Cửa gió nan Z"):
        heso = _pick_heso(config_key, profit_rates)
        updates = {cfg["inputs"]["W"]:W, cfg["inputs"]["H"]:H,
                   cfg["inputs"]["heso_LN"]:heso, cfg["inputs"]["ghi_chu"]:note}

    price, err = call_proxy(sheet_name, updates, cfg["output"])
    if err and not price:
        return 0.0, err
    if price==0:
        return 0.0, f"Sheets trả về 0 — kiểm tra ô input/output"
    warn_str = "; ".join(warn_parts)
    _price_cache[ck] = (price, warn_str)
    return price, warn_str

# ─── PARSE BOQ ─────────────────────────────────────────────
def parse_boq(wb_boq, wb_boq_val):
    ws    = wb_boq.active
    ws_v  = wb_boq_val.active
    last_col = ws.max_column

    # Tìm header row
    header_row = None; filter_col = None
    header_keywords = ['lọc','stt','nội dung','khối lượng','đơn vị','chất liệu']
    for ri in range(1, min(30, ws.max_row+1)):
        found=0
        for ci in range(1, ws.max_column+1):
            val = ws.cell(row=ri,column=ci).value
            if val:
                ct = str(val).strip().lower()
                if ct=='lọc': filter_col=ci
                for kw in header_keywords:
                    if kw in ct: found+=1; break
        if found>=3: header_row=ri; break
    if not header_row:
        raise ValueError("Không tìm thấy header row!")

    col_mapping = {}
    for ci in range(1, ws.max_column+1):
        h = str(ws.cell(row=header_row,column=ci).value or '').lower().strip()
        if   'nội dung' in h or 'diễn giải' in h or 'danh mục' in h: col_mapping['content']=ci
        elif 'số lượng' in h or h in ('sl','qty'):                    col_mapping['quantity']=ci
        elif 'loại động cơ' in h or 'loại đc' in h:                   col_mapping['loai_dc']=ci
        elif 'số động cơ' in h or 'số đc' in h:                       col_mapping['motor']=ci
        elif 'động cơ' in h or 'đ/c' in h or h=='dc':                 col_mapping.setdefault('motor',ci)
        elif 'đvt' in h or 'đơn vị' in h:                            col_mapping['dvt']=ci
        elif 'khối lượng' in h or h in ('kl','klượng'):              col_mapping['khoiluong']=ci
        elif 'độ dày' in h or 'dày' in h:                            col_mapping['thickness']=ci
        elif 'chất liệu' in h or 'vật liệu' in h:                    col_mapping['material']=ci

    ctx = {'product_type':None,'tole_type':None,'thickness':None,'ei':None}
    parsed=[]
    unrecognized=[]
    summary={'ducts':{},'valves':{},'grilles':{}}

    for ri in range(header_row+1, ws.max_row+1):
        if filter_col:
            fv = str(ws.cell(row=ri,column=filter_col).value or '').upper().strip()
            if fv!='EU':
                row_text=' '.join([str(ws.cell(row=ri,column=c).value or '') for c in range(1,ws.max_column+1)])
                dt=detect_product_type(row_text)
                if dt: ctx['product_type']=dt
                t=detect_tole_type(row_text); tk=detect_thickness(row_text); e=detect_ei(row_text)
                if t: ctx['tole_type']=t
                if tk: ctx['thickness']=tk
                if e: ctx['ei']=e
                elif dt: ctx['ei']=None
                continue

        row_text=' '.join([str(ws.cell(row=ri,column=c).value or '') for c in range(1,ws.max_column+1)])
        if not row_text.strip(): continue

        product_type=detect_product_type(row_text) or ctx['product_type']
        if not product_type:
            unrecognized.append({'row':ri,'text':row_text[:100]}); continue

        ei=detect_ei(row_text) or ctx['ei']

        if product_type in GRILLE_TYPES or product_type in VALVE_TYPES:
            ei_val = ei if product_type in VALVE_TYPES else None
            if product_type in ('Van FD','Van MFD') and not ei_val: ei_val='EI60'
            tole_type=thickness=None
        else:
            tole_type=None; thickness=None
            if 'material' in col_mapping:
                mv=ws_v.cell(row=ri,column=col_mapping['material']).value
                if mv: tole_type=detect_tole_type(str(mv))
            if not tole_type: tole_type=detect_tole_type(row_text) or ctx['tole_type']
            if 'thickness' in col_mapping:
                tv=ws_v.cell(row=ri,column=col_mapping['thickness']).value
                if tv:
                    ts=str(tv).replace(',','.')
                    for mm,key in [('0.58','0.58mm'),('0.75','0.75mm'),('0.95','0.95mm'),('1.15','1.15mm')]:
                        if mm in ts: thickness=key; break
            if not thickness: thickness=detect_thickness(row_text) or ctx['thickness']
            ei_val=ei

        dims=extract_dimensions(row_text, product_type)
        dvt_original=''
        if 'dvt' in col_mapping:
            dvt_original=str(ws_v.cell(row=ri,column=col_mapping['dvt']).value or '')
        quantity=1
        ref_col_q=col_mapping.get('quantity') or col_mapping.get('khoiluong')
        if ref_col_q:
            qv=ws_v.cell(row=ri,column=ref_col_q).value
            if qv and isinstance(qv,(int,float)) and qv>0: quantity=float(qv)
        motor_count=extract_motor_count(row_text)
        if 'motor' in col_mapping:
            mv=ws_v.cell(row=ri,column=col_mapping['motor']).value
            if mv and isinstance(mv,(int,float)): motor_count=int(mv)
        loai_dc_raw=''
        if 'loai_dc' in col_mapping:
            lv=ws_v.cell(row=ri,column=col_mapping['loai_dc']).value
            if lv: loai_dc_raw=str(lv).strip().upper()
        note=extract_note(row_text)
        ei_default_note=''
        if product_type in ('Van FD','Van MFD') and not detect_ei(row_text) and not ctx['ei']:
            ei_default_note='Tạm tính EI60 — kiểm tra lại'

        item={'row_idx':ri,'product_type':product_type,'tole_type':tole_type,
              'thickness':thickness,'ei':ei_val,'dimensions':dims,
              'quantity':quantity,'motor_count':motor_count,'loai_dc_raw':loai_dc_raw,
              'note':note,'ei_default_note':ei_default_note,'dvt_original':dvt_original}
        parsed.append(item)

        if product_type in DUCT_TYPES:
            key=f"Tole {tole_type or '?'} - {thickness or '?'}"
            if ei_val: key+=f" - {ei_val}"
            if key not in summary['ducts']: summary['ducts'][key]={'count':0,'m2_total':0}
            summary['ducts'][key]['count']+=quantity
        elif product_type in VALVE_TYPES:
            key=product_type+(f" - {ei_val}" if ei_val else "")
            summary['valves'][key]=summary['valves'].get(key,0)+quantity
        elif product_type in GRILLE_TYPES:
            summary['grilles'][product_type]=summary['grilles'].get(product_type,0)+quantity

    return parsed, unrecognized, summary, header_row, col_mapping, last_col, ws.title

# ─── TÍNH m² (Python) ──────────────────────────────────────
def _calc_m2(product_type, dims):
    W=dims.get("W",0) or 0; H=dims.get("H",0) or 0
    W2=dims.get("W2",0) or 0; H2=dims.get("H2",0) or 0
    W3=dims.get("W3",0) or 0; H3=dims.get("H3",0) or 0
    L=dims.get("L",0) or 0; R=(dims.get("R",0) or dims.get("D",0) or 0)
    E=dims.get("angle",0) or 90
    if product_type in ("Ống gió thẳng","Tiêu âm"):  m2=(W+H)*2*L/1e6
    elif product_type=="Ống gió bịt đầu":             m2=(W+H)*2*L/1e6+W*H/1e6
    elif product_type=="Ống tròn":                    D=dims.get("D",0) or R or W; m2=math.pi*D*L/1e6
    elif product_type in ("Cút tròn","Cút"):          W2e=W2 or W; H2e=H2 or H; m2=(math.pi*(4*R+W+W2e)/8*(W+H+W2e+H2e))*E/90/1e6
    elif product_type in ("Chân rẽ","Côn thu","Côn đầu máy"):
        Wa=W2 or W; Ha=H2 or H
        m2=((W+Wa)*math.sqrt(L**2+((H-Ha)/2)**2)+(H+Ha)*math.sqrt(L**2+((W-Wa)/2)**2))/1e6
    elif product_type=="Côn vuông tròn":
        m2=((W+math.pi*R/4)*math.sqrt(L**2+((H-math.pi*R/4)**2)/4)+(H+math.pi*R/4)*math.sqrt(L**2+((W-math.pi*R/4)**2)/4))/1e6
    elif product_type=="Hộp gió":                     m2=((W+H)*2*L+W*H)/1e6
    elif product_type=="Cổ bạt mềm tròn":             m2=R*math.pi/1000
    elif product_type=="Cổ bạt mềm vuông":            m2=(W+H)*2/1000
    elif product_type=="Tee":
        W2e=W2 or W; H2e=H2 or H; W3e=W3 or W; H3e=H3 or H
        m2=(2*(W+H)*(L-1.5*W2e)+(math.pi*(3*W2e+2/3*W)*(W2e+2/3*W+H2e+H)-(H2e+H)*(math.pi*1.5*W2e))/8+(math.pi*(3*W3e+2/3*W)*(W3e+2/3*W+H3e+H)-(H3e+H)*(math.pi*1.5*W3e))/8)/1e6
    else: m2=0.0
    return max(round(m2,4),0)

# ─── CÔNG THỨC m² EXCEL ────────────────────────────────────
def get_m2_formula(product_type, row, sc):
    W=f"{get_column_letter(sc+1)}{row}"; H=f"{get_column_letter(sc+2)}{row}"
    W2=f"{get_column_letter(sc+3)}{row}"; H2=f"{get_column_letter(sc+4)}{row}"
    W3=f"{get_column_letter(sc+5)}{row}"; H3=f"{get_column_letter(sc+6)}{row}"
    L=f"{get_column_letter(sc+7)}{row}"; R=f"{get_column_letter(sc+8)}{row}"
    E=f"{get_column_letter(sc+9)}{row}"
    if product_type in ['Ống gió thẳng','Tiêu âm']:    return f"=({W}+{H})*2*{L}/1000000"
    elif product_type=='Ống gió bịt đầu':              return f"=({W}+{H})*2*{L}/1000000+{W}*{H}/1000000"
    elif product_type=='Ống tròn':                     return f"=PI()*{R}*{L}/1000000"
    elif product_type in ('Cút tròn','Cút'):           return f"=(PI()*(4*{R}+{W}+IF({W2}=0,{W},{W2}))/8*({W}+{H}+IF({W2}=0,{W},{W2})+IF({H2}=0,{H},{H2})))*IF({E}=0,90,{E})/90/1000000"
    elif product_type in ('Chân rẽ','Côn thu','Côn đầu máy'): return f"=((IF({W2}=0,{W}*2,{W}+{W2}))*SQRT({L}^2+((IF({H2}=0,0,{H}-{H2}))/2)^2)+(IF({H2}=0,{H}*2,{H}+{H2}))*SQRT({L}^2+((IF({W2}=0,0,{W}-{W2}))/2)^2))/1000000"
    elif product_type=='Côn vuông tròn':               return f"=(({W}+PI()*{R}/4)*SQRT({L}^2+(({H}-PI()*{R}/4)^2)/4)+({H}+PI()*{R}/4)*SQRT({L}^2+(({W}-PI()*{R}/4)^2)/4))/1000000"
    elif product_type=='Hộp gió':                      return f"=(({W}+{H})*2*{L}+{W}*{H})/1000000"
    elif product_type=='Cổ bạt mềm tròn':             return f"={R}*PI()/1000"
    elif product_type=='Cổ bạt mềm vuông':            return f"=({W}+{H})*2/1000"
    elif product_type=='Tee':
        return f"=(2*({W}+{H})*({L}-1.5*{W2})+(PI()*(3*{W2}+2/3*{W})*({W2}+2/3*{W}+{H2}+{H})-({H2}+{H})*(PI()*1.5*{W2}))/8+(PI()*(3*{W3}+2/3*{W})*({W3}+2/3*{W}+{H3}+{H})-({H3}+{H})*(PI()*1.5*{W3}))/8)/10^6"
    return ""

def get_connection(text):
    t=text.lower()
    if 'bích' in t or 'flange' in t: return 'Bích'
    if 'tes' in t or 'tdf' in t: return 'TES/TDF'
    if 'gân' in t or 'pittsburg' in t: return 'Gân'
    return ''

# ─── TẠO FILE EXCEL BÁO GIÁ ────────────────────────────────
def generate_excel(wb_boq, wb_boq_val, parsed_data, summary, header_row,
                   col_mapping, last_col, boq_sheet_name,
                   tole_prices, profit_rates, mfd_config, progress_cb=None):
    ws_boq     = wb_boq.active
    ws_boq_val = wb_boq_val.active
    start_col  = last_col + 1
    new_headers=['Loại','W (mm)','H (mm)',"W' (mm)","H' (mm)","W'' (mm)","H'' (mm)",
                 'L (mm)','R(Ø) (mm)','Độ lệch/Góc','m²/cái','Tổng m²','ĐVT','Khối lượng',
                 'Kết nối','Chủng loại','Độ dày','Chuẩn EI','Số động cơ',
                 'Đơn giá m²','Đơn giá','Thành tiền','Ghi chú BG']

    yellow_fill = PatternFill(start_color='FFFF00',end_color='FFFF00',fill_type='solid')
    header_font = Font(name='Times New Roman',bold=True,size=11)
    normal_font = Font(name='Times New Roman',size=11)
    thin_border = Border(left=Side(style='thin'),right=Side(style='thin'),
                         top=Side(style='thin'),bottom=Side(style='thin'))
    center_align= Alignment(horizontal='center',vertical='center')

    for i,h in enumerate(new_headers):
        c=ws_boq.cell(row=header_row,column=start_col+i,value=h)
        c.fill=yellow_fill; c.font=header_font; c.border=thin_border; c.alignment=center_align

    qty_col=col_mapping.get('quantity'); kl_col=col_mapping.get('khoiluong')

    def sc(col_offset, value, row):
        c=ws_boq.cell(row=row,column=start_col+col_offset,value=value)
        c.font=normal_font; return c

    m2_computed={}; m2_total_map={}; tt_map={}
    total=len(parsed_data)
    log_lines=[]

    for idx, item in enumerate(parsed_data):
        if progress_cb: progress_cb(idx, total)
        row=item['row_idx']; dims=item['dimensions']
        price_note=''
        row_text=' '.join([str(ws_boq.cell(row=row,column=c).value or '') for c in range(1,last_col+1)])

        sc(0,item['product_type'],row)

        if item['product_type']=='Cút tròn':
            D_value=dims['D'] or dims['W']
            if D_value:
                for off in [1,2,3,4]: sc(off,D_value,row)
                sc(8,D_value/2,row)
        else:
            if dims['W']:  sc(1,dims['W'],row)
            if dims['H']:  sc(2,dims['H'],row)
            if dims['W2']: sc(3,dims['W2'],row)
            if dims['H2']: sc(4,dims['H2'],row)
            if dims['W3']: sc(5,dims['W3'],row)
            if dims['H3']: sc(6,dims['H3'],row)

        L_value=dims['L']
        need_L=['Ống gió thẳng','Ống gió bịt đầu','Ống tròn','Chân rẽ','Côn thu',
                'Côn vuông tròn','Zét','Tee','Hộp gió','Côn đầu máy','Tiêu âm']
        if item['product_type'] in need_L and L_value==0:
            L_value=1000; price_note='Tạm tính L=1000mm'
        if L_value: sc(7,L_value,row)

        R_value=dims['R'] or dims['D']
        if item['product_type']=='Ống tròn':
            R_value=dims['D'] or dims['R'] or dims['W']
            if R_value==0: price_note=(price_note+'; ' if price_note else '')+'Thiếu D'
        elif item['product_type']=='Cút' and R_value==0 and dims['W']:
            R_value=dims['W']/2; price_note=(price_note+'; ' if price_note else '')+'Tạm tính R=W/2'
        if R_value: sc(8,R_value,row)

        if item['product_type'] in ('Cút','Cút tròn'):
            sc(9,dims['angle'] if dims['angle']>0 else 90,row)
            if dims['angle']==0: price_note=(price_note+'; ' if price_note else '')+'Tạm tính 90°'
        elif dims['offset']:
            sc(9,dims['offset'],row)

        if item['product_type'] in DUCT_TYPES:
            m2f=get_m2_formula(item['product_type'],row,start_col)
            if m2f: sc(10,m2f,row)
            ref_col=kl_col or qty_col
            if ref_col: sc(13,f"={get_column_letter(ref_col)}{row}",row)
            else: sc(13,item['quantity'],row)
            m2_cell=f"{get_column_letter(start_col+10)}{row}"
            kl_cell=f"{get_column_letter(start_col+13)}{row}"
            sc(11,f"={m2_cell}*{kl_cell}",row)
            _m2_cai=_calc_m2(item['product_type'],dims)
            _kl=item['quantity']
            if ref_col:
                v=ws_boq_val.cell(row=row,column=ref_col).value
                if isinstance(v,(int,float)) and v>0: _kl=float(v)
            m2_computed[row]=_m2_cai
            m2_total_map[row]=round(_m2_cai*_kl,4)

        dvt=item['dvt_original'] if item['dvt_original'] else ('m²' if item['product_type'] in DUCT_TYPES else 'Cái')
        sc(12,dvt,row)

        if item['product_type'] not in DUCT_TYPES:
            if kl_col: sc(13,f"={get_column_letter(kl_col)}{row}",row)
            elif qty_col: sc(13,f"={get_column_letter(qty_col)}{row}",row)
            else: sc(13,item['quantity'],row)

        conn=get_connection(row_text)
        if conn: sc(14,conn,row)

        if item['product_type'] in DUCT_TYPES and item['product_type']!='Tiêu âm':
            if item['tole_type']: sc(15,item['tole_type'],row)
            if item['thickness']: sc(16,item['thickness'],row)

        if item['ei']: sc(17,item['ei'],row)

        if item['product_type']=='Van MFD':
            if item['motor_count']>0: sc(18,item['motor_count'],row)
            else: price_note=(price_note+'; ' if price_note else '')+'THIẾU SỐ ĐỘNG CƠ!'

        if item['product_type'] in DUCT_TYPES:
            key=f"Tole {item['tole_type'] or '?'} - {item['thickness'] or '?'}"
            if item['ei']: key+=f" - {item['ei']}"
            don_gia_m2=tole_prices.get(key,0)
            sc(19,don_gia_m2,row)
            m2_cell=f"{get_column_letter(start_col+10)}{row}"
            price_m2_cell=f"{get_column_letter(start_col+19)}{row}"
            sc(20,f"=ROUND({m2_cell}*{price_m2_cell},-2)",row)
            tt_map[row]=round(m2_total_map.get(row,0)*don_gia_m2,-2)
        else:
            price, api_note = get_price_from_sheets(item, profit_rates, mfd_config)
            ws_boq.cell(row=row,column=start_col+20).value=price if price else None
            ws_boq.cell(row=row,column=start_col+20).font=normal_font
            _kl=item['quantity']
            if kl_col:
                _kl_raw=ws_boq_val.cell(row=row,column=kl_col).value
                if isinstance(_kl_raw,(int,float)): _kl=_kl_raw
            tt_map[row]=round(price*_kl,-2) if price else 0
            W=dims.get('W',0); H=dims.get('H',0)
            is_cache="[cache]" in (api_note or "")
            status="⚡" if is_cache else ("✅" if price else "⚠️")
            line=f"{status} Row{row}: {item['product_type']} {W}×{H} → {price:,.0f} đ" + (" (cache)" if is_cache else "")
            log_lines.append(line)
            if api_note: price_note=(price_note+'; ' if price_note else '')+api_note

        u=get_column_letter(start_col+20); k=get_column_letter(start_col+13)
        sc(21,f"={u}{row}*{k}{row}",row)

        all_notes=[n for n in [price_note,item['note'],item.get('ei_default_note','')] if n]
        if all_notes: sc(22,'; '.join(all_notes),row)

    col_widths=[15,8,8,8,8,8,8,8,10,10,10,10,6,10,10,10,10,10,10,12,14,14,25]
    for i,w in enumerate(col_widths):
        ws_boq.column_dimensions[get_column_letter(start_col+i)].width=w

    # ─── SHEET TỔNG HỢP ────────────────────────────────────
    if 'Tổng hợp' in wb_boq.sheetnames: del wb_boq['Tổng hợp']
    ws_th=wb_boq.create_sheet('Tổng hợp',0)

    _thin=Side(style='thin'); _border=Border(left=_thin,right=_thin,top=_thin,bottom=_thin)
    def _w(row,col,val=None,bold=False,fill=None,align='center',num_fmt=None,size=11,italic=False,color='000000'):
        c=ws_th.cell(row=row,column=col,value=val)
        c.font=Font(name='Times New Roman',bold=bold,size=size,italic=italic,color=color)
        c.alignment=Alignment(horizontal=align,vertical='center',wrap_text=True)
        c.border=_border
        if fill: c.fill=PatternFill(start_color=fill,end_color=fill,fill_type='solid')
        if num_fmt: c.number_format=num_fmt
        return c

    C_TITLE='1F3864'; C_SUBHDR='2F5496'; C_GROUP='D6E4F0'; C_SUBTOT='FFF2CC'
    C_GRAND='E2EFDA'; C_WHITE='FFFFFF'; C_GRAY='F2F2F2'
    FMT_MONEY='#,##0'

    ws_th.column_dimensions['A'].width=6; ws_th.column_dimensions['B'].width=30
    ws_th.column_dimensions['C'].width=35; ws_th.column_dimensions['D'].width=7
    ws_th.column_dimensions['E'].width=10; ws_th.column_dimensions['F'].width=14
    ws_th.column_dimensions['G'].width=14; ws_th.column_dimensions['H'].width=18

    ws_th.merge_cells('A1:H1')
    c=ws_th['A1']; c.value='TỔNG HỢP KHỐI LƯỢNG - GIÁ TRỊ'
    c.font=Font(name='Times New Roman',bold=True,size=14,color='FFFFFF')
    c.alignment=Alignment(horizontal='center',vertical='center')
    c.fill=PatternFill(start_color=C_TITLE,end_color=C_TITLE,fill_type='solid'); c.border=_border
    ws_th.row_dimensions[1].height=30

    ws_th.merge_cells('A2:H2')
    c=ws_th['A2']; c.value=''
    c.font=Font(name='Times New Roman',bold=True,size=11,color=C_TITLE)
    c.alignment=Alignment(horizontal='center',vertical='center')
    c.fill=PatternFill(start_color='D6E4F0',end_color='D6E4F0',fill_type='solid'); c.border=_border

    hdr_cols=['STT','Nội dung','Vật liệu / Quy cách','ĐVT','Quy cách','Tổng m²','Đơn giá m²','Thành tiền (đ)']
    ws_th.row_dimensions[3].height=36
    for ci,(txt) in enumerate(hdr_cols,1):
        _w(3,ci,txt,bold=True,fill=C_SUBHDR,align='center',size=11,color='FFFFFF')

    ong_gio_data=defaultdict(lambda:{'kl':0,'tt':0,'don_gia':0})
    ong_gio_ei=defaultdict(lambda:{'kl':0,'tt':0,'don_gia':0})
    tieu_am={'kl':0,'tt':0}
    van_chay=defaultdict(lambda:{'so_luong':0,'tt':0})
    van_khac=defaultdict(lambda:{'so_luong':0,'tt':0})
    cua_gio={'so_luong':0,'tt':0}
    pk_khac=defaultdict(lambda:{'kl':0,'tt':0})

    VAN_CHAY_TYPES=['Van FD','Van MFD']; VAN_KHAC_TYPES=['Van VCD tay gạt','Van 1 chiều NRD','Van xả áp']

    for item in parsed_data:
        pt=item['product_type']; dims=item['dimensions']; qty=item['quantity']; row=item['row_idx']
        m2_total_val=m2_total_map.get(row,0); tt_real=tt_map.get(row,0)
        ref_col=kl_col or qty_col
        if ref_col:
            v=ws_boq_val.cell(row=row,column=ref_col).value
            if isinstance(v,(int,float)) and v>0: qty=float(v)

        if pt=='Tiêu âm':
            tieu_am['kl']+=float(m2_total_val) if m2_total_val else float(qty)
            tieu_am['tt']+=tt_real
        elif pt in DUCT_TYPES and pt!='Tiêu âm':
            tole=item['tole_type'] or '?'; thick=item['thickness'] or '?'; ei=item['ei']
            m2v=float(m2_total_val) if m2_total_val else 0
            pk=f"Tole {tole} - {thick}"; 
            if ei: pk+=f" - {ei}"
            don_gia_m2=tole_prices.get(pk,0)
            if ei:
                ong_gio_ei[(tole,thick,ei)]['kl']+=m2v
                ong_gio_ei[(tole,thick,ei)]['tt']+=tt_real
                ong_gio_ei[(tole,thick,ei)]['don_gia']=don_gia_m2
            else:
                ong_gio_data[(tole,thick)]['kl']+=m2v
                ong_gio_data[(tole,thick)]['tt']+=tt_real
                ong_gio_data[(tole,thick)]['don_gia']=don_gia_m2
        elif pt in VAN_CHAY_TYPES:
            van_chay[pt]['so_luong']+=int(qty); van_chay[pt]['tt']+=tt_real
        elif pt in VAN_KHAC_TYPES:
            van_khac[pt]['so_luong']+=int(qty); van_khac[pt]['tt']+=tt_real
        elif pt in GRILLE_TYPES:
            cua_gio['so_luong']+=int(qty); cua_gio['tt']+=tt_real
        else:
            pk_khac[pt]['kl']+=qty; pk_khac[pt]['tt']+=tt_real

    def tole_label(tole,thick):
        tl={'Z08':'Tôn Z08','Z12':'Tôn hoa sen Z12','Z18':'Tôn Z18','Z275':'Tôn Z275','?':'Tôn (chưa xác định)'}
        return f"{tl.get(tole,tole)} - dày {thick}"
    van_names={'Van FD':'Van chặn lửa FD','Van MFD':'Van chặn khói lửa MFD',
               'Van VCD tay gạt':'Van điều chỉnh lưu lượng VCD',
               'Van 1 chiều NRD':'Van 1 chiều NRD','Van xả áp':'Van xả áp PRD'}

    r=4; stt=0; data_rows=[]
    total_grand=0

    _c_m2=get_column_letter(start_col+11); _c_tole=get_column_letter(start_col+15)
    _c_thick=get_column_letter(start_col+16); _c_ei=get_column_letter(start_col+17)
    _boq=f"'{boq_sheet_name}'"

    def sumifs_m2(tole,thick,ei=None):
        rng=f"{_boq}!{_c_m2}:{_c_m2}"
        c_tl=f"{_boq}!{_c_tole}:{_c_tole}"; c_tk=f"{_boq}!{_c_thick}:{_c_thick}"; c_ei=f"{_boq}!{_c_ei}:{_c_ei}"
        if ei: return f'=SUMIFS({rng},{c_tl},"{tole}",{c_tk},"{thick}",{c_ei},"{ei}")'
        return f'=SUMIFS({rng},{c_tl},"{tole}",{c_tk},"{thick}",{c_ei},"")'

    def write_group_header(title):
        nonlocal r
        ws_th.merge_cells(f'A{r}:H{r}')
        c=ws_th[f'A{r}']; c.value=title
        c.font=Font(name='Times New Roman',bold=True,size=11,color=C_TITLE)
        c.alignment=Alignment(horizontal='left',vertical='center')
        c.fill=PatternFill(start_color=C_GROUP,end_color=C_GROUP,fill_type='solid'); c.border=_border
        for col in range(2,9):
            ws_th.cell(row=r,column=col).fill=PatternFill(start_color=C_GROUP,end_color=C_GROUP,fill_type='solid')
            ws_th.cell(row=r,column=col).border=_border
        ws_th.row_dimensions[r].height=18; r+=1

    def write_data_row(stt_val,noi_dung,vat_lieu,dvt,quy_cach,kl,don_gia_m2,tt,fill=None):
        nonlocal r
        data_rows.append(r)
        f=fill or (C_GRAY if stt_val%2==0 else C_WHITE)
        ws_th.row_dimensions[r].height=18
        _w(r,1,stt_val,bold=False,fill=f,align='center')
        _w(r,2,noi_dung,bold=False,fill=f,align='left')
        _w(r,3,vat_lieu,bold=False,fill=f,align='left')
        _w(r,4,dvt,bold=False,fill=f,align='center')
        _w(r,5,quy_cach,bold=False,fill=f,align='center')
        _w(r,6,kl,bold=False,fill=f,align='right',num_fmt='#,##0')
        _w(r,7,don_gia_m2 or None,bold=False,fill=f,align='right',num_fmt=FMT_MONEY)
        if don_gia_m2: _w(r,8,f"=F{r}*G{r}",bold=False,fill=f,align='right',num_fmt=FMT_MONEY)
        else:          _w(r,8,tt,bold=False,fill=f,align='right',num_fmt=FMT_MONEY)
        r+=1

    def _write_subtot_group(label,grp_start_r):
        nonlocal r
        ws_th.merge_cells(f'A{r}:E{r}')
        c=ws_th[f'A{r}']; c.value=f'    {label}'
        c.font=Font(name='Times New Roman',bold=True,size=11,color='7B4500')
        c.alignment=Alignment(horizontal='left',vertical='center')
        c.fill=PatternFill(start_color=C_SUBTOT,end_color=C_SUBTOT,fill_type='solid'); c.border=_border
        for col in range(2,9):
            ws_th.cell(row=r,column=col).fill=PatternFill(start_color=C_SUBTOT,end_color=C_SUBTOT,fill_type='solid')
            ws_th.cell(row=r,column=col).border=_border
        _w(r,6,f'=SUM(F{grp_start_r}:F{r-1})',bold=True,fill=C_SUBTOT,align='right',num_fmt='#,##0',color='7B4500')
        _w(r,7,None,bold=True,fill=C_SUBTOT,align='right',color='7B4500')
        _w(r,8,f'=SUM(H{grp_start_r}:H{r-1})',bold=True,fill=C_SUBTOT,align='right',num_fmt=FMT_MONEY,color='7B4500')
        ws_th.row_dimensions[r].height=18; r+=1

    def write_subtotal(label,kl,tt):
        nonlocal r
        ws_th.row_dimensions[r].height=18
        ws_th.merge_cells(f'A{r}:F{r}')
        c=ws_th[f'A{r}']; c.value=f'    {label}'
        c.font=Font(name='Times New Roman',bold=True,size=11,color='7B4500')
        c.alignment=Alignment(horizontal='left',vertical='center')
        c.fill=PatternFill(start_color=C_SUBTOT,end_color=C_SUBTOT,fill_type='solid'); c.border=_border
        for col in range(2,9):
            ws_th.cell(row=r,column=col).fill=PatternFill(start_color=C_SUBTOT,end_color=C_SUBTOT,fill_type='solid')
            ws_th.cell(row=r,column=col).border=_border
        _w(r,7,None,bold=True,fill=C_SUBTOT,align='right',num_fmt='#,##0',color='7B4500')
        _w(r,8,tt,bold=True,fill=C_SUBTOT,align='right',num_fmt=FMT_MONEY,color='7B4500')
        r+=1

    if ong_gio_data:
        write_group_header('I.  Ống gió & phụ kiện (tôn mạ kẽm)')
        grp_tt=0; grp_start=r
        for key,val in sorted(ong_gio_data.items()):
            tole,thick=key; stt+=1
            write_data_row(stt,'Ống gió + PK',tole_label(tole,thick),'m²',thick.replace('mm',''),
                           sumifs_m2(tole,thick),val.get('don_gia',0),round(val['tt']))
            grp_tt+=val['tt']
        _write_subtot_group('Cộng ống gió + phụ kiện',grp_start)
        ws_th.row_dimensions[r].height=18; r+=1; total_grand+=grp_tt

    if ong_gio_ei:
        write_group_header('II.  Ống gió & phụ kiện đạt chuẩn chịu lửa (EI)')
        grp_tt=0; grp_start=r
        for key,val in sorted(ong_gio_ei.items()):
            tole,thick,ei=key; stt+=1
            write_data_row(stt,f'Ống gió + PK {ei}',f'{tole_label(tole,thick)} / Chuẩn {ei}',
                           'm²',f'{thick.replace("mm","")} - {ei}',
                           sumifs_m2(tole,thick,ei),val.get('don_gia',0),round(val['tt']))
            grp_tt+=val['tt']
        _write_subtot_group('Cộng ống gió chịu lửa',grp_start)
        ws_th.row_dimensions[r].height=18; r+=1; total_grand+=grp_tt

    if tieu_am['tt']>0:
        write_group_header('III.  Tiêu âm')
        stt+=1
        write_data_row(stt,'Bộ tiêu âm','—','m²','—',round(tieu_am['kl'],2),0,round(tieu_am['tt']))
        total_grand+=tieu_am['tt']

    if van_chay:
        write_group_header('IV.  Van chặn khói lửa (Van FD / Van MFD)')
        grp_tt=0
        for pt,val in van_chay.items():
            stt+=1
            heso=profit_rates.get(pt,DEFAULT_HESO.get(pt,1.2))
            write_data_row(stt,van_names.get(pt,pt),f'Hệ số LN: {heso}','cái','—',val['so_luong'],None,round(val['tt']))
            grp_tt+=val['tt']
        write_subtotal('Cộng van chịu lửa',None,round(grp_tt)); total_grand+=grp_tt

    if van_khac:
        write_group_header('V.  Van gió (VCD / NRD / PRD)')
        grp_tt=0
        for pt,val in van_khac.items():
            stt+=1
            heso=profit_rates.get(pt,DEFAULT_HESO.get(pt,1.2))
            write_data_row(stt,van_names.get(pt,pt),f'Hệ số LN: {heso}','cái','—',val['so_luong'],None,round(val['tt']))
            grp_tt+=val['tt']
        write_subtotal('Cộng van gió',None,round(grp_tt)); total_grand+=grp_tt

    if cua_gio['tt']>0:
        write_group_header('VI.  Cửa gió')
        stt+=1
        heso_cg=profit_rates.get('Cửa gió nan bầu dục',profit_rates.get('Cửa gió nan T',profit_rates.get('Cửa gió nan Z',1.3)))
        write_data_row(stt,'Cửa gió các loại',f'Hệ số LN: {heso_cg}','cái','—',cua_gio['so_luong'],None,round(cua_gio['tt']))
        total_grand+=cua_gio['tt']

    if pk_khac:
        write_group_header('VII.  Phụ kiện khác')
        grp_tt=0
        for pt,val in pk_khac.items():
            stt+=1
            write_data_row(stt,pt,'—','cái','—',round(val['kl'],2),None,round(val['tt']))
            grp_tt+=val['tt']
        if len(pk_khac)>1: write_subtotal('Cộng phụ kiện khác',None,round(grp_tt))
        total_grand+=grp_tt

    if data_rows:
        sum_parts=[]; start_dr=data_rows[0]; prev_dr=data_rows[0]
        for dr in data_rows[1:]+[None]:
            if dr!=prev_dr+1:
                sum_parts.append(f'H{start_dr}' if start_dr==prev_dr else f'H{start_dr}:H{prev_dr}')
                start_dr=dr
            prev_dr=dr
        sum_formula='=SUM('+','.join(sum_parts)+')'
    else:
        sum_formula=f'=SUM(H4:H{r-1})'

    ws_th.row_dimensions[r].height=20
    ws_th.merge_cells(f'A{r}:G{r}')
    c=ws_th[f'A{r}']; c.value='TỔNG GIÁ TRỊ TRƯỚC THUẾ'
    c.font=Font(name='Times New Roman',bold=True,size=12,color='1A5C2A')
    c.alignment=Alignment(horizontal='left',vertical='center')
    c.fill=PatternFill(start_color=C_GRAND,end_color=C_GRAND,fill_type='solid'); c.border=_border
    for col in range(2,9):
        ws_th.cell(row=r,column=col).fill=PatternFill(start_color=C_GRAND,end_color=C_GRAND,fill_type='solid')
        ws_th.cell(row=r,column=col).border=_border
    _w(r,8,sum_formula,bold=True,fill=C_GRAND,align='right',num_fmt=FMT_MONEY,color='1A5C2A',size=12)
    r_before_tax=r; r+=1

    ws_th.row_dimensions[r].height=18
    ws_th.merge_cells(f'A{r}:G{r}')
    c=ws_th[f'A{r}']; c.value='    Thuế GTGT 10%'
    c.font=Font(name='Times New Roman',bold=False,size=11,color='843C0C')
    c.alignment=Alignment(horizontal='left',vertical='center')
    c.fill=PatternFill(start_color='FCE4D6',end_color='FCE4D6',fill_type='solid'); c.border=_border
    for col in range(2,9):
        ws_th.cell(row=r,column=col).fill=PatternFill(start_color='FCE4D6',end_color='FCE4D6',fill_type='solid')
        ws_th.cell(row=r,column=col).border=_border
    r_tax=r
    _w(r,8,f'=ROUND(H{r_before_tax}*0.1,0)',bold=False,fill='FCE4D6',align='right',num_fmt=FMT_MONEY,color='843C0C'); r+=1

    ws_th.row_dimensions[r].height=22
    ws_th.merge_cells(f'A{r}:G{r}')
    c=ws_th[f'A{r}']; c.value='TỔNG GIÁ TRỊ SAU THUẾ'
    c.font=Font(name='Times New Roman',bold=True,size=13,color='FFFFFF')
    c.alignment=Alignment(horizontal='left',vertical='center')
    c.fill=PatternFill(start_color='1F3864',end_color='1F3864',fill_type='solid'); c.border=_border
    for col in range(2,9):
        ws_th.cell(row=r,column=col).fill=PatternFill(start_color='1F3864',end_color='1F3864',fill_type='solid')
        ws_th.cell(row=r,column=col).border=_border
    _w(r,8,f'=H{r_before_tax}+H{r_tax}',bold=True,fill='1F3864',align='right',num_fmt=FMT_MONEY,color='FFFFFF',size=13); r+=1

    r+=1
    ws_th.merge_cells(f'A{r}:H{r}')
    c=ws_th[f'A{r}']; c.value='Ghi chú: Giá trị tổng hợp từ BOQ. Điền tên dự án tại ô A2.'
    c.font=Font(name='Times New Roman',italic=True,size=10,color='595959')
    c.alignment=Alignment(horizontal='left',vertical='center',wrap_text=True)
    ws_th.row_dimensions[r].height=24

    return wb_boq, total_grand, log_lines

# ====================================================================
# STREAMLIT UI
# ====================================================================
st.set_page_config(page_title="Tool Báo Giá Ống Gió", page_icon="🌬️", layout="wide")

st.markdown("""
<style>
    .main-title { font-size:2rem; font-weight:700; color:#1F3864; margin-bottom:0; }
    .sub-title  { font-size:1rem; color:#666; margin-bottom:1.5rem; }
    .step-badge { background:#1F3864; color:white; border-radius:50%; width:28px; height:28px;
                  display:inline-flex; align-items:center; justify-content:center;
                  font-weight:700; font-size:0.9rem; margin-right:8px; }
    .stDownloadButton > button { background:#1F3864; color:white; font-size:1.1rem;
                                  padding:0.6rem 2rem; border-radius:8px; }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">🌬️ Tool Báo Giá Ống Gió & Phụ Kiện</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">v8.0 — Tích hợp Google Sheets API · Xử lý van & cửa gió tự động</div>', unsafe_allow_html=True)

# ── Kiểm tra proxy ───────────────────────────────────────────
with st.sidebar:
    st.header("⚙️ Trạng thái")
    if st.button("🔍 Kiểm tra kết nối Sheets"):
        with st.spinner("Đang kiểm tra..."):
            try:
                r = requests.get(PROXY_URL, timeout=10)
                data = r.json()
                if data.get("ok"):
                    st.success("✅ Kết nối Google Sheets OK")
                else:
                    st.error(f"❌ {data.get('message','Lỗi không rõ')}")
            except Exception as e:
                st.error(f"❌ Không kết nối được: {e}")

    st.markdown("---")
    st.caption("**Hướng dẫn:**\n1. Upload file BOQ (Excel)\n2. Xem phân tích\n3. Nhập đơn giá & hệ số\n4. Tạo & tải file báo giá")

# ── BƯỚC 1: Upload ───────────────────────────────────────────
st.markdown("### <span class='step-badge'>1</span> Upload file BOQ", unsafe_allow_html=True)
uploaded_file = st.file_uploader("Chọn file BOQ (.xlsx)", type=["xlsx"], label_visibility="collapsed")

if not uploaded_file:
    st.info("📂 Chờ upload file BOQ để bắt đầu...")
    st.stop()

# Load workbooks
file_bytes = uploaded_file.read()
wb_boq     = load_workbook(io.BytesIO(file_bytes))
wb_boq_val = load_workbook(io.BytesIO(file_bytes), data_only=True)

try:
    parsed_data, unrecognized, summary, header_row, col_mapping, last_col, boq_sheet_name = \
        parse_boq(wb_boq, wb_boq_val)
except Exception as e:
    st.error(f"❌ Lỗi đọc file: {e}")
    st.stop()

# ── BƯỚC 2: Kết quả phân tích ───────────────────────────────
st.markdown("### <span class='step-badge'>2</span> Kết quả phân tích BOQ", unsafe_allow_html=True)

col1, col2, col3 = st.columns(3)
with col1:
    st.metric("Tổng item", len(parsed_data))
with col2:
    van_cua_count = sum(1 for i in parsed_data if i['product_type'] in VALVE_TYPES+GRILLE_TYPES)
    st.metric("Van / Cửa gió", van_cua_count)
with col3:
    st.metric("Không nhận diện", len(unrecognized), delta=f"-{len(unrecognized)}" if unrecognized else None, delta_color="inverse")

tab1, tab2, tab3 = st.tabs(["🔩 Ống gió", "🔄 Van", "🌀 Cửa gió"])
with tab1:
    if summary['ducts']:
        for k,v in summary['ducts'].items(): st.write(f"**{k}**: {v['count']} item")
    else: st.write("_(không có)_")
with tab2:
    if summary['valves']:
        for k,v in summary['valves'].items(): st.write(f"**{k}**: {v} cái")
    else: st.write("_(không có)_")
with tab3:
    if summary['grilles']:
        for k,v in summary['grilles'].items(): st.write(f"**{k}**: {v} cái")
    else: st.write("_(không có)_")

if unrecognized:
    with st.expander(f"⚠️ {len(unrecognized)} item không nhận diện"):
        for u in unrecognized[:20]:
            st.caption(f"Row {u['row']}: {u['text'][:100]}")

# ── BƯỚC 3: Nhập thông số ────────────────────────────────────
st.markdown("### <span class='step-badge'>3</span> Nhập thông số báo giá", unsafe_allow_html=True)

with st.form("settings_form"):
    tole_prices  = {}
    profit_rates = {}
    mfd_config   = {}

    # Đơn giá tole
    if summary['ducts']:
        st.subheader("📌 Đơn giá tôn (VNĐ/m²)")
        tole_keys = list(summary['ducts'].keys())
        cols = st.columns(min(len(tole_keys), 2))
        for i, key in enumerate(tole_keys):
            with cols[i % 2]:
                val = st.number_input(f"{key}", min_value=0, value=0, step=1000,
                                      key=f"tole_{i}", format="%d")
                tole_prices[key] = val

    # Van MFD config
    has_mfd = any('Van MFD' in k for k in summary['valves'])
    if has_mfd:
        st.subheader("📌 Cấu hình Van MFD")
        c1, c2, c3 = st.columns(3)
        with c1:
            brand = st.selectbox("Hãng động cơ", ["Benimo", "Meiformer"])
            mfd_config['brand'] = brand
        with c2:
            mfd_config['body_profit']  = st.number_input("Hệ số LN thân van", value=1.2, step=0.05, format="%.2f")
        with c3:
            mfd_config['motor_profit'] = st.number_input("Hệ số LN động cơ",  value=1.15,step=0.05, format="%.2f")

    # Hệ số LN
    profit_items = [
        ('Van FD',                 1.2),
        ('Van VCD tay gạt',        1.3),
        ('Van 1 chiều NRD',        1.2),
        ('Van xả áp',              1.2),
        ('Cửa gió nan bầu dục',    1.3),
        ('Cửa gió nan T',          1.3),
        ('Cửa gió nan Z',          1.3),
    ]
    present = [(k,d) for k,d in profit_items if any(k in x for x in list(summary['valves'])+list(summary['grilles']))]
    if present:
        st.subheader("📌 Hệ số lợi nhuận van & cửa gió")
        cols = st.columns(min(len(present), 3))
        for i, (item_key, default) in enumerate(present):
            with cols[i % 3]:
                val = st.number_input(item_key, value=default, step=0.05, format="%.2f", key=f"pr_{i}")
                profit_rates[item_key] = val

    submitted = st.form_submit_button("🚀 Tạo File Báo Giá", use_container_width=True)

# ── BƯỚC 4: Xử lý & Download ────────────────────────────────
if submitted:
    _price_cache.clear()  # reset cache khi chạy mới

    st.markdown("### <span class='step-badge'>4</span> Đang xử lý...", unsafe_allow_html=True)

    progress_bar  = st.progress(0)
    status_text   = st.empty()
    log_container = st.expander("📋 Log xử lý van/cửa gió", expanded=False)

    def update_progress(idx, total):
        pct = int((idx / total) * 100)
        progress_bar.progress(pct)
        status_text.text(f"⏳ Đang xử lý item {idx+1}/{total}...")

    try:
        # Reload workbooks fresh
        wb_boq_fresh     = load_workbook(io.BytesIO(file_bytes))
        wb_boq_val_fresh = load_workbook(io.BytesIO(file_bytes), data_only=True)

        wb_result, total_grand, log_lines = generate_excel(
            wb_boq_fresh, wb_boq_val_fresh,
            parsed_data, summary, header_row,
            col_mapping, last_col, boq_sheet_name,
            tole_prices, profit_rates, mfd_config,
            progress_cb=update_progress
        )

        progress_bar.progress(100)
        status_text.text("✅ Hoàn tất!")

        with log_container:
            for line in log_lines:
                st.text(line)

        # Lưu ra bytes
        out_buf = io.BytesIO()
        wb_result.save(out_buf)
        out_buf.seek(0)
        out_filename = f"BaoGia_{uploaded_file.name.replace('.xlsx','')}_v8.xlsx"

        tax = round(total_grand * 0.1)
        c1, c2 = st.columns(2)
        with c1:
            st.metric("💰 Tổng trước thuế", f"{total_grand:,.0f} đ")
        with c2:
            st.metric("💰 Tổng sau thuế (10%)", f"{total_grand + tax:,.0f} đ")

        st.download_button(
            label="⬇️ Tải file báo giá (.xlsx)",
            data=out_buf,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    except Exception as e:
        st.error(f"❌ Lỗi: {e}")
        import traceback
        st.code(traceback.format_exc())
