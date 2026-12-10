import os
import io
import re
import ast
import json
from datetime import datetime
from typing import Optional, Any, Dict
import pandas as pd
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import fitz  # PyMuPDF renders PDFs directly to images in memory
from PIL import Image
import easyocr
import requests
import urllib3
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from starlette.concurrency import run_in_threadpool
from pydantic import BaseModel, Field

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Initialize EasyOCR reader
reader_ocr = easyocr.Reader(['en'], gpu=False)

app = FastAPI(
    title="NMDC Energy Contract Automation Engine",
    description="Enterprise AI Document Extraction & Clean Contract Generator",
    version="30.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["*"]
)

NMDC_TOKEN = "sjhadliashdlkxdjkhsxjkashdkjqa"
NMDC_HEADERS = {
    "Authorization": f"Bearer {NMDC_TOKEN}",
    "Token": NMDC_TOKEN
}
OCR_LAYOUT_URL = "https://ai.nmdc-group.com/llm/ocr_layout/v1"
TEXT_LLM_URL = "https://ai.nmdc-group.com/llm/api/text/v1"

# Standard ISO-3166 3-letter Country Registry
ISO_COUNTRY_MAP = {
    "AFG": {"en": "Afghanistan", "ar": "أفغانستان", "airport_en": "Kabul", "airport_ar": "كابول"},
    "ARE": {"en": "United Arab Emirates", "ar": "دولة الإمارات العربية المتحدة", "airport_en": "Abu Dhabi", "airport_ar": "أبوظبي"},
    "BGD": {"en": "Bangladesh", "ar": "بنغلاديش", "airport_en": "Dhaka", "airport_ar": "دكا"},
    "CAN": {"en": "Canada", "ar": "كندا", "airport_en": "Toronto", "airport_ar": "تورونتو"},
    "CHN": {"en": "China", "ar": "الصين", "airport_en": "Beijing", "airport_ar": "بكين"},
    "EGY": {"en": "Egypt", "ar": "مصر", "airport_en": "Cairo", "airport_ar": "القاهرة"},
    "FRA": {"en": "France", "ar": "فرنسا", "airport_en": "Paris", "airport_ar": "باريس"},
    "GBR": {"en": "United Kingdom", "ar": "المملكة المتحدة", "airport_en": "London", "airport_ar": "لندن"},
    "IDN": {"en": "Indonesia", "ar": "إندونيسيا", "airport_en": "Jakarta", "airport_ar": "جاكرتا"},
    "IND": {"en": "India", "ar": "الهند", "airport_en": "Chennai", "airport_ar": "تشيناي"},
    "JOR": {"en": "Jordan", "ar": "الأردن", "airport_en": "Amman", "airport_ar": "عمان"},
    "LBN": {"en": "Lebanon", "ar": "لبنان", "airport_en": "Beirut", "airport_ar": "بيروت"},
    "LKA": {"en": "Sri Lanka", "ar": "سريلانكا", "airport_en": "Colombo", "airport_ar": "كولومبو"},
    "MMR": {"en": "Myanmar", "ar": "ميانمار", "airport_en": "Yangon", "airport_ar": "يانغون"},
    "MYS": {"en": "Malaysia", "ar": "ماليزيا", "airport_en": "Kuala Lumpur", "airport_ar": "كوالالمبور"},
    "NPL": {"en": "Nepal", "ar": "نيبال", "airport_en": "Kathmandu", "airport_ar": "كاتماندو"},
    "PAK": {"en": "Pakistan", "ar": "باكستان", "airport_en": "Islamabad", "airport_ar": "إسلام آباد"},
    "PHL": {"en": "Philippines", "ar": "الفلبين", "airport_en": "Manila", "airport_ar": "مانيلا"},
    "SDN": {"en": "Sudan", "ar": "السودان", "airport_en": "Khartoum", "airport_ar": "الخرطوم"},
    "SYR": {"en": "Syria", "ar": "سوريا", "airport_en": "Damascus", "airport_ar": "دمشق"},
    "USA": {"en": "United States", "ar": "الولايات المتحدة", "airport_en": "Washington", "airport_ar": "واشنطن"},
    "VNM": {"en": "Vietnam", "ar": "فيتنام", "airport_en": "Hanoi", "airport_ar": "هانوي"},
    "YEM": {"en": "Yemen", "ar": "اليمن", "airport_en": "Sanaa", "airport_ar": "صنعاء"},
}

def find_project_file(filename_candidates: list) -> Optional[str]:
    search_dirs = [".", "..", "backend", os.path.dirname(os.path.abspath(__file__))]
    for d in search_dirs:
        for fname in filename_candidates:
            path = os.path.abspath(os.path.join(d, fname))
            if os.path.exists(path):
                return path
        if os.path.exists(d):
            for f in os.listdir(d):
                if f.endswith(".docx") and ("template" in f.lower() or "single" in f.lower() or "contract" in f.lower()):
                    return os.path.abspath(os.path.join(d, f))
    return None

grading_path = find_project_file(["Grading structure.xlsx", "grading structure.xlsx", "Grading_structure.xlsx"])
df_grading = pd.read_excel(grading_path) if grading_path else None

def lookup_grade_and_category(housing_val: float) -> dict:
    if df_grading is None or df_grading.empty or housing_val <= 0:
        return {
            "grade": "Professionals",
            "category_en": "Professionals",
            "category_ar": "المتخصصين"
        }
    df_sorted = df_grading.sort_values(by="HOUSING", ascending=False)
    matched = df_sorted[df_sorted["HOUSING"] <= housing_val]
    row = matched.iloc[0] if not matched.empty else df_sorted.iloc[-1]
    return {
        "grade": str(row.get("GRADE", "A4")),
        "category_en": str(row.get("JOB CATEGORY NAME ENGLESH", "Professionals")),
        "category_ar": str(row.get("JOB CATEGORY NAME ARABIC", "المتخصصين"))
    }

class ExtractedContractData(BaseModel):
    contract_date: str = Field(default_factory=lambda: datetime.now().strftime("%d/%m/%Y"))
    full_name: str = "Candidate"
    full_name_ar: str = "المرشح"
    passport_number: str = ""
    dob: str = ""
    gender: str = "Male"
    salutation_en: str = "Mr."
    salutation_ar: str = "السيد"
    nationality_en: str = ""
    nationality_ar: str = ""
    residence_country_en: str = "United Arab Emirates"
    residence_country_ar: str = "دولة الإمارات العربية المتحدة"
    designation_en: str = ""
    designation_ar: str = ""
    department_en: str = ""
    department_ar: str = ""
    job_category_en: Optional[str] = None
    job_category_ar: Optional[str] = None
    basic_salary: float = 0.0
    consolidated_allowance: float = 0.0
    housing_allowance: float = 0.0
    working_hours_per_day: int = 9
    working_days_per_week: int = 5
    annual_leave_days: int = 30
    home_airport: str = ""
    home_airport_ar: str = ""
    home_country: str = ""
    home_country_ar: str = ""
    marital_status: str = "Single"
    marital_status_ar: str = "أعزب"

# ==========================================
# DYNAMIC AI ARABIC TRANSLATION
# ==========================================

def dynamic_translate_to_arabic(text: str, context: str = "name") -> str:
    """Uses Team Lead's Text LLM API to translate/transliterate English names and titles to Arabic dynamically."""
    if not text or not text.strip():
        return ""
    
    prompt = f"Translate or transliterate this {context} into formal Arabic script only. Do not add explanations: '{text.strip()}'"
    try:
        resp = requests.post(
            TEXT_LLM_URL,
            headers=NMDC_HEADERS,
            data={"Prompt": prompt, "prompt": prompt, "text": prompt},
            verify=False,
            timeout=8
        )
        if resp.status_code == 200:
            cleaned = resp.text.strip().replace('"', '').replace("'", "").replace("```", "")
            # Check if output contains Arabic script
            if re.search(r"[\u0600-\u06FF]", cleaned):
                # Take first line
                return cleaned.splitlines()[0].strip()
    except Exception as e:
        print(f"Dynamic translation error: {e}")
    return text.strip()

# ==========================================
# STANDARD ICAO DOC 9303 MRZ PARSER
# ==========================================

def format_date_string(date_raw: str) -> str:
    """Standardizes date strings (e.g., '27 MAY 1993' or '930527') to DD/MM/YYYY."""
    month_map = {
        "JAN": "01", "FEB": "02", "MAR": "03", "APR": "04",
        "MAY": "05", "JUN": "06", "JUL": "07", "AUG": "08",
        "SEP": "09", "OCT": "10", "NOV": "11", "DEC": "12"
    }
    clean = date_raw.upper().strip()
    for m_name, m_num in month_map.items():
        if m_name in clean:
            parts = re.split(r"[\s/-]+", clean)
            if len(parts) >= 3:
                day = parts[0].zfill(2)
                year = parts[2]
                return f"{day}/{m_num}/{year}"

    # YYMMDD numeric string
    if len(clean) == 6 and clean.isdigit():
        yy = int(clean[0:2])
        mm = clean[2:4]
        dd = clean[4:6]
        century = "19" if yy > 35 else "20"
        return f"{dd}/{mm}/{century}{yy:02d}"

    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", clean)
    if m:
        d, mth, y = m.groups()
        if len(y) == 2:
            y = f"19{y}" if int(y) > 35 else f"20{y}"
        return f"{d.zfill(2)}/{mth.zfill(2)}/{y}"

    return date_raw

def convert_bytes_to_images(file_bytes: bytes) -> list:
    images = []
    try:
        pdf_doc = fitz.open(stream=file_bytes, filetype="pdf")
        for page in pdf_doc:
            pix = page.get_pixmap(dpi=300)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            images.append(img)
    except Exception:
        try:
            img = Image.open(io.BytesIO(file_bytes))
            images.append(img)
        except Exception:
            pass
    return images

def extract_passport_data_easyocr(file_bytes: bytes) -> dict:
    images = convert_bytes_to_images(file_bytes)
    all_text = []

    for img in images:
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        ocr_results = reader_ocr.readtext(buf.getvalue(), detail=0)
        all_text.extend(ocr_results)

    clean_text = "\n".join(all_text)
    data = {}

    # 1. Standard ICAO Doc 9303 TD3 MRZ Parsing
    # Normalizes lines containing at least 25 characters of alphanumeric and '<'
    norm_lines = [re.sub(r"[^A-Z0-9<]", "", l.upper().strip()) for l in all_text if len(re.sub(r"[^A-Z0-9<]", "", l.upper().strip())) >= 25]

    for i in range(len(norm_lines) - 1):
        l1 = norm_lines[i]
        l2 = norm_lines[i+1]

        # Line 1 begins with P or Document Type (e.g., PV, PA, P<) and contains name separators
        if l1.startswith("P") and len(l1) >= 30:
            issuing_code = l1[2:5].replace("<", "")
            raw_name = l1[5:]

            # Parse Name
            if "<<" in raw_name:
                parts = raw_name.split("<<")
                surname = parts[0].replace("<", " ").strip()
                given = parts[1].replace("<", " ").strip() if len(parts) > 1 else ""
                full_name = f"{given} {surname}".title().strip()
            else:
                full_name = raw_name.replace("<", " ").title().strip()

            # Line 2 structure: [Passport No (0:9)][check digit][Nationality (10:13)][DOB (13:19)][check digit][Sex (20)]
            if len(l2) >= 21:
                pass_no = l2[0:9].replace("<", "").strip()
                nat_code = l2[10:13].replace("<", "").strip()
                dob_raw = l2[13:19]
                sex = l2[20].upper()

                c_code = nat_code if nat_code in ISO_COUNTRY_MAP else issuing_code
                country_info = ISO_COUNTRY_MAP.get(c_code, {
                    "en": c_code, "ar": c_code, "airport_en": "Abu Dhabi", "airport_ar": "أبوظبي"
                })

                data = {
                    "full_name": full_name,
                    "passport_number": pass_no,
                    "dob": format_date_string(dob_raw),
                    "gender": "Female" if sex == "F" else "Male",
                    "nationality_en": country_info["en"],
                    "nationality_ar": country_info["ar"],
                    "home_country": country_info["en"],
                    "home_country_ar": country_info["ar"],
                    "home_airport": country_info["airport_en"],
                    "home_airport_ar": country_info["airport_ar"],
                    "mrz_detected": True
                }
                break

    # 2. Visual Inspection Fallback (if MRZ is occluded)
    if not data.get("passport_number"):
        m_pass = re.search(r"(?:Passport\s*(?:No|Number|#|blg)?|Pasaporte\s*blg|Doc\s*No)[^\w]*([A-Z0-9]{7,10})\b", clean_text, re.IGNORECASE)
        if not m_pass:
            m_pass = re.search(r"\b([A-Z]{1,2}[0-9]{6,8}[A-Z0-9]?)\b", clean_text)
        if m_pass:
            data["passport_number"] = m_pass.group(1).strip()

    if not data.get("dob"):
        m_dob = re.search(r"(?:Date\s*of\s*birth|DOB|Birth|Kapanganakan)[^\d]*(\d{1,2}[\s/-][A-Za-z0-9]{2,9}[\s/-]\d{2,4})", clean_text, re.IGNORECASE)
        if m_dob:
            data["dob"] = format_date_string(m_dob.group(1).strip())

    if not data.get("gender"):
        is_fem = re.search(r"\b(FEMALE|Sex[^\w]*F|Kasarian[^\w]*F)\b", clean_text, re.IGNORECASE) or "/F" in clean_text
        data["gender"] = "Female" if is_fem else "Male"

    # Nationality lookup from visual text
    if not data.get("nationality_en"):
        for code, info in ISO_COUNTRY_MAP.items():
            if info["en"].upper() in clean_text.upper() or code in clean_text.upper():
                data["nationality_en"] = info["en"]
                data["nationality_ar"] = info["ar"]
                data["home_country"] = info["en"]
                data["home_country_ar"] = info["ar"]
                data["home_airport"] = info["airport_en"]
                data["home_airport_ar"] = info["airport_ar"]
                break

    return data

# ==========================================
# JOB OFFER EXTRACTION & CONSOLIDATION
# ==========================================

def extract_job_offer_text(file_bytes: bytes, filename: str) -> str:
    try:
        pdf_doc = fitz.open(stream=file_bytes, filetype="pdf")
        text = "\n".join([page.get_text() for page in pdf_doc]).strip()
        lines = []
        for line in text.splitlines():
            if re.search(r"\b[A-Za-z] [A-Za-z] [A-Za-z]", line):
                words = re.split(r"  +", line)
                lines.append(" ".join(["".join(w.split()) for w in words]))
            else:
                lines.append(line)
        cleaned = "\n".join(lines)
        if len(cleaned) > 80:
            return cleaned
    except Exception:
        pass

    files = {"file": (filename, file_bytes, "application/pdf")}
    data = {"page_numbers": "1", "all_pages": "true"}
    try:
        resp = requests.post(OCR_LAYOUT_URL, headers=NMDC_HEADERS, files=files, data=data, verify=False, timeout=20)
        if resp.status_code == 200:
            res_json = resp.json()
            if isinstance(res_json, dict):
                return str(res_json.get("text") or res_json.get("content") or res_json)
            return str(res_json)
    except Exception:
        pass

    images = convert_bytes_to_images(file_bytes)
    extracted = []
    for img in images:
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        extracted.extend(reader_ocr.readtext(buf.getvalue(), detail=0))
    return "\n".join(extracted)

def merge_and_finalize_contract_data(pass_data: dict, offer_text: str) -> ExtractedContractData:
    result = {}

    # Extract Offer Name
    m_name = re.search(r"Name\s*of\s*Employee\s*[:|,]?\s*([A-Za-z\s]+?)(?:\n|Position|$)", offer_text, re.IGNORECASE)
    if not m_name:
        m_name = re.search(r"Dear\s+([A-Za-z\s]+?)(?:,|\n|$)", offer_text, re.IGNORECASE)
    offer_name = m_name.group(1).strip() if m_name else ""
    offer_name = re.sub(r"(?:Abu Dhabi.*|UAE.*|,.*)", "", offer_name).strip()

    # Prioritize Passport Legal Name if extracted from MRZ
    if pass_data.get("full_name"):
        result["full_name"] = pass_data["full_name"]
    elif offer_name:
        result["full_name"] = offer_name
    else:
        result["full_name"] = "Candidate"

    # Dynamic Arabic Name Translation using LLM
    result["full_name_ar"] = dynamic_translate_to_arabic(result["full_name"], context="full name")

    # Map verified passport details
    for k in ["passport_number", "dob", "gender", "nationality_en", "nationality_ar", "home_country", "home_country_ar", "home_airport", "home_airport_ar"]:
        if pass_data.get(k):
            result[k] = pass_data[k]

    is_fem = result.get("gender", "Male").lower() == "female"
    result["salutation_en"] = "Ms." if is_fem else "Mr."
    result["salutation_ar"] = "السيدة" if is_fem else "السيد"

    # Designation & Department from Offer
    m_des = re.search(r"(?:Designation|Position)\s*[:|]?\s*([A-Za-z\s/&]+?)(?:,|\n|in which|\.|$)", offer_text, re.IGNORECASE)
    des_en = m_des.group(1).strip() if m_des else "Staff Member"
    result["designation_en"] = des_en
    result["designation_ar"] = dynamic_translate_to_arabic(des_en, context="job title")

    # Infer Department
    if "IT" in des_en.upper() or "SUPPORT" in des_en.upper() or "ENGINEER" in des_en.upper():
        result["department_en"] = "IT Department"
        result["department_ar"] = "إدارة تقنية المعلومات"
    elif "LEGAL" in des_en.upper() or "SECRETARY" in des_en.upper():
        result["department_en"] = "Legal"
        result["department_ar"] = "الشؤون القانونية"
    else:
        result["department_en"] = "Operations"
        result["department_ar"] = "العمليات"

    # Compensation Extraction
    m_basic = re.search(r"Basic\s*salary\s*(?:AED)?\s*([0-9,]+(?:\.\d{2})?)", offer_text, re.IGNORECASE)
    result["basic_salary"] = float(m_basic.group(1).replace(",", "")) if m_basic else 3500.0

    m_cons = re.search(r"Consolidat(?:ed|e)\s*Allowance\s*(?:AED)?\s*([0-9,]+(?:\.\d{2})?)", offer_text, re.IGNORECASE)
    result["consolidated_allowance"] = float(m_cons.group(1).replace(",", "")) if m_cons else 0.0

    m_house = re.search(r"Housing\s*Allowance\s*(?:AED)?\s*([0-9,]+(?:\.\d{2})?)", offer_text, re.IGNORECASE)
    result["housing_allowance"] = float(m_house.group(1).replace(",", "")) if m_house else 0.0

    # Schedule & Leave
    m_hrs = re.search(r"\(?(\d+)[-\s]*hours?\s*per\s*day", offer_text, re.IGNORECASE)
    result["working_hours_per_day"] = int(m_hrs.group(1)) if m_hrs else 9

    m_days = re.search(r"(\d+)\s*days?\s*a\s*week", offer_text, re.IGNORECASE)
    result["working_days_per_week"] = int(m_days.group(1)) if m_days else 5

    m_leave = re.search(r"Annual\s*Leave[^\d]*(\d+)\s*(?:Calendar\s+)?(?:Days|days)", offer_text, re.IGNORECASE)
    result["annual_leave_days"] = int(m_leave.group(1)) if m_leave else 30

    result["residence_country_en"] = "United Arab Emirates"
    result["residence_country_ar"] = "دولة الإمارات العربية المتحدة"
    result["marital_status"] = "Single"
    result["marital_status_ar"] = "أعزب"

    return ExtractedContractData.model_validate(result)

# ==========================================
# CLEAN CONTRACT DOCX BUILDER
# ==========================================

def set_arabic_format(paragraph, text: str, font_size: float = 10.5):
    paragraph.text = text
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    pPr = paragraph._element.get_or_add_pPr()
    bidi = pPr.find(qn("w:bidi"))
    if bidi is None:
        bidi = OxmlElement("w:bidi")
        pPr.insert(0, bidi)
    bidi.set(qn("w:val"), "1")

    for run in paragraph.runs:
        rPr = run._element.get_or_add_rPr()
        rtl = rPr.find(qn("w:rtl"))
        if rtl is None:
            rtl = OxmlElement("w:rtl")
            rPr.append(rtl)
        rtl.set(qn("w:val"), "1")

        lang = rPr.find(qn("w:lang"))
        if lang is None:
            lang = OxmlElement("w:lang")
            rPr.append(lang)
        lang.set(qn("w:bidi"), "ar-AE")
        lang.set(qn("w:val"), "ar-AE")

        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:cs"), "Traditional Arabic")
        rFonts.set(qn("w:ascii"), "Traditional Arabic")
        rFonts.set(qn("w:hAnsi"), "Traditional Arabic")
        run.font.size = Pt(font_size)

def remove_mail_merge_linkage(doc: docx.Document):
    """Permanently removes Mail Merge XML settings to prevent Word SQL security popups."""
    try:
        settings_element = doc.settings.element
        for child in list(settings_element):
            if child.tag.endswith("mailMerge"):
                settings_element.remove(child)
        for rel in list(doc.part.rels.values()):
            if "settings" in rel.reltype:
                settings_part = rel.target_part
                for s_rel_id in list(settings_part.rels.keys()):
                    del settings_part.rels[s_rel_id]
    except Exception as e:
        print(f"Error removing mail merge: {e}")

def generate_clean_contract_docx(data: ExtractedContractData, grading: dict) -> bytes:
    template_path = find_project_file([
        "template.docx",
        "template.docx.docx",
        "NMDC Group - Employment Contract - Single.docx",
        "contract_template.docx"
    ])
    if not template_path:
        raise FileNotFoundError("Master contract template DOCX not found.")

    doc = docx.Document(template_path)
    remove_mail_merge_linkage(doc)

    gross = data.basic_salary + data.consolidated_allowance + data.housing_allowance
    basic_str = f"AED{data.basic_salary:,.2f}"
    cons_str = f"AED{data.consolidated_allowance:,.2f}" if data.consolidated_allowance > 0 else "AED0.00"
    house_str = f"AED{data.housing_allowance:,.2f}" if data.housing_allowance > 0 else ""
    gross_str = f"AED{gross:,.2f}"

    date_str = f"\u200E{data.contract_date}\u200E"
    dob = f"\u200E{data.dob}\u200E"
    pass_no = f"\u200E{data.passport_number}\u200E"

    is_female = data.gender.lower() == "female"
    salut_en = "Ms." if is_female else "Mr."
    salut_ar = "السيدة" if is_female else "السيد"
    born_ar = "المولودة" if is_female else "المولود"
    nat_prefix_ar = "مواطنة" if is_female else "مواطن"
    reside_ar = "وتقيم في" if is_female else "ويقيم في"
    holder_ar = "حاملة جواز سفر رقم" if is_female else "حامل جواز سفر رقم"

    # Populate Table 0 (Page 1 Parties)
    if len(doc.tables) >= 1 and len(doc.tables[0].columns) == 2:
        t0 = doc.tables[0]
        t0.rows[1].cells[0].text = f"This Employment Agreement (“Agreement”) is made on, {date_str}"
        set_arabic_format(t0.rows[1].cells[1].paragraphs[0], f"أُبرم عقد العمل الماثل (يُشار إليه في ما يلي باسم 'العقد') في تاريخ {date_str}", font_size=10.5)

        t0.rows[2].cells[0].text = (
            f"Between \nThe NMDC Group PJSC, whose registered office is at P.O Box 3649, Musaffah, Abu Dhabi, United Arab Emirates, referred to hereinafter as the \n"
            f"“Company”; \nAnd \n"
            f"{salut_en} {data.full_name}, born on {dob}  national of  {data.nationality_en}, having passport number, {pass_no} residing at {data.residence_country_en}"
        )

        cell_ar = t0.rows[2].cells[1]
        cell_ar.text = ""
        p0 = cell_ar.paragraphs[0]
        set_arabic_format(p0, "بين", font_size=10.5)

        p1 = cell_ar.add_paragraph()
        set_arabic_format(p1, 'إن إم دي سي جروب ش م ع .الكائن مكتبها المسجّل في ص. ب. 3649،مصفح،     أبو ظبي، دولة الإمارات العربية المتحدة، يُشار إليها في ما يلي باسم "الشركة"؛', font_size=10.5)

        p2 = cell_ar.add_paragraph()
        set_arabic_format(p2, "و", font_size=10.5)

        p3 = cell_ar.add_paragraph()
        set_arabic_format(p3, f"{salut_ar} {data.full_name_ar} ، {born_ar} في {dob}، {nat_prefix_ar} {data.nationality_ar} ، {holder_ar}{pass_no} ، {reside_ar} {data.residence_country_ar}", font_size=10.5)

    # Populate Table 1 (Key Terms)
    if len(doc.tables) >= 2 and len(doc.tables[1].columns) == 4:
        t1 = doc.tables[1]
        leave_str = f"{data.annual_leave_days} Calendar Days"
        leave_ar_str = f"{data.annual_leave_days} يوماً تقويمياً"

        for row in t1.rows:
            label = row.cells[0].text.strip()
            if "Designation" in label and len(row.cells) >= 3:
                row.cells[1].text = data.designation_en
                set_arabic_format(row.cells[2].paragraphs[0], data.designation_ar)
            elif "Job Category Level" in label and len(row.cells) >= 3:
                row.cells[1].text = grading["category_en"]
                set_arabic_format(row.cells[2].paragraphs[0], grading["category_ar"])
            elif "Department" in label and len(row.cells) >= 3:
                row.cells[1].text = data.department_en
                set_arabic_format(row.cells[2].paragraphs[0], data.department_ar)
            elif "Status of Employment" in label and len(row.cells) >= 3:
                row.cells[1].text = data.marital_status
                set_arabic_format(row.cells[2].paragraphs[0], data.marital_status_ar)
            elif "Monthly Basic Salary" in label and len(row.cells) >= 3:
                row.cells[1].text = basic_str
                set_arabic_format(row.cells[2].paragraphs[0], basic_str)
            elif "Consolidated Allowance" in label or "FOT allowance" in label:
                if len(row.cells) >= 3:
                    row.cells[1].text = cons_str
                    set_arabic_format(row.cells[2].paragraphs[0], cons_str)
            elif "Accommodation Allowance" in label and len(row.cells) >= 3:
                row.cells[1].text = house_str
                set_arabic_format(row.cells[2].paragraphs[0], house_str)
            elif "Gross Salary" in label and len(row.cells) >= 3:
                row.cells[1].text = gross_str
                set_arabic_format(row.cells[2].paragraphs[0], gross_str)
            elif "Working Hours" in label and len(row.cells) >= 3:
                row.cells[1].text = f"    {data.working_hours_per_day} Working Hours Per Day; (with entitlement to one hour lunch break that does not count towards working hours). \nThe department, based on business requirements, has the flexibility to adopt different working hours and days"
                set_arabic_format(row.cells[2].paragraphs[0], f"   {data.working_hours_per_day} ساعات عمل في اليوم؛ (بالإضافة إلى استراحة الغداء مدتها ساعة واحدة لا تحتسب من ضمن ساعات العمل) \nيتمتع القسم، بناءً على متطلبات العمل، بالمرونة في اعتماد ساعات وأيام عمل مختلفة.")
            elif "Working Days" in label and len(row.cells) >= 3:
                row.cells[1].text = f"  {data.working_days_per_week} Days Per Week \nThe department, based on business requirements, has the flexibility to adopt different working hours and days."
                set_arabic_format(row.cells[2].paragraphs[0], f" {data.working_days_per_week} أيام عمل في الأسبوع\nيتمتع القسم، بناءً على متطلبات العمل، بالمرونة في اعتماد ساعات وأيام عمل مختلفة.")
            elif "Home of Record" in label and len(row.cells) >= 3:
                row.cells[1].text = data.home_country
                set_arabic_format(row.cells[2].paragraphs[0], data.home_country_ar)
            elif "Nearest International Airport" in label and len(row.cells) >= 3:
                row.cells[1].text = data.home_airport
                set_arabic_format(row.cells[2].paragraphs[0], data.home_airport_ar)
            elif "Annual Leave" in label and len(row.cells) >= 3:
                row.cells[1].text = leave_str
                set_arabic_format(row.cells[2].paragraphs[0], leave_ar_str)

    out_stream = io.BytesIO()
    doc.save(out_stream)
    out_stream.seek(0)
    return out_stream.getvalue()

@app.post("/api/generate-contract")
async def generate_contract(
    passport: UploadFile = File(...),
    job_offer: UploadFile = File(...)
):
    try:
        pass_bytes = await passport.read()
        offer_bytes = await job_offer.read()

        pass_data = await run_in_threadpool(extract_passport_data_easyocr, pass_bytes)
        offer_text = await run_in_threadpool(extract_job_offer_text, offer_bytes, job_offer.filename)

        extracted: ExtractedContractData = await run_in_threadpool(
            merge_and_finalize_contract_data, pass_data, offer_text
        )

        grading = lookup_grade_and_category(extracted.housing_allowance)
        docx_bytes = await run_in_threadpool(generate_clean_contract_docx, extracted, grading)

        safe_name = extracted.full_name.replace(" ", "_") if extracted.full_name else "Candidate"
        return StreamingResponse(
            io.BytesIO(docx_bytes),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={
                "Content-Disposition": f'attachment; filename="NMDC_Employment_Contract_{safe_name}.docx"',
                "X-Employee-Name": extracted.full_name,
                "X-Employee-Grade": grading["grade"],
                "X-Employee-Category": grading["category_en"]
            }
        )
    except Exception as e:
        print(f"Backend Error: {e}")
        raise HTTPException(status_code=500, detail=f"Contract generation failed: {str(e)}")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)