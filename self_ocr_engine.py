import io
import re
import numpy as np
import cv2
from PIL import Image, ImageOps
from rapidocr_onnxruntime import RapidOCR

# సర్వర్ స్టార్ట్ అయినప్పుడు ఒకేసారి లోడ్ అవుతుంది (RAM సేఫ్ & ఫాస్ట్)
_ocr_engine = None

def get_ocr_engine():
    global _ocr_engine
    if _ocr_engine is None:
        _ocr_engine = RapidOCR()
    return _ocr_engine

KNOWN_DISTRICTS = [
    'RAJANNA SIRCILLA', 'HYDERABAD', 'KARIMNAGAR', 'WARANGAL', 'NIZAMABAD',
    'KHAMMAM', 'NALGONDA', 'MEDAK', 'ADILABAD', 'MAHABUBNAGAR',
    'RANGAREDDY', 'SANGAREDDY', 'SIDDIPET', 'JAGTIAL', 'PEDDAPALLI', 'KAMARREDDY'
]

KNOWN_MANDALS = [
    'SIRCILLA', 'YELLAREDDIPET', 'MUSTABAD', 'GAMBHIRAOPET', 'VEERANAPET',
    'ELLANTHAKUNTA', 'BOINPALLE', 'THANGALLAPALLY', 'CHANDURTHY', 'RUDRANGI', 'MEERPET'
]

JUNK_WORDS = {
    'TELANGANA', 'ANDHRA PRADESH', 'INDIA', 'ADDRESS', 'TO', 'C/O', 'S/O', 'D/O', 'W/O',
    'PRINT DATE', 'UIDAI', 'AADHAAR', 'AADHAR', 'PIN', 'PINCODE', 'DIST', 'MANDAL', 'VILLAGE',
    'GOVERNMENT OF INDIA', 'UNIQUE IDENTIFICATION AUTHORITY OF INDIA', 'MALE', 'FEMALE'
}

def preprocess_image(image_bytes: bytes, max_side: int = 1100) -> np.ndarray:
    """ఫోటోను సరిచేసి, సైజు తగ్గించి, అక్షరాలు స్పష్టంగా కనిపించేలా మెరుగుపరుస్తుంది."""
    pil_img = Image.open(io.BytesIO(image_bytes))
    pil_img = ImageOps.exif_transpose(pil_img)
    if pil_img.mode != "RGB":
        pil_img = pil_img.convert("RGB")

    w, h = pil_img.size
    longest = max(w, h)
    if longest > max_side:
        scale = max_side / float(longest)
        pil_img = pil_img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)

    img_np = np.array(pil_img)
    pil_img.close()

    # OpenCV BGR + CLAHE contrast enhancement
    bgr = cv2.cvtColor(img_np, cv2.COLOR_RGB2BGR)
    lab = cv2.cvtColor(bgr, cv2.COLOR_BGR2LAB)
    l, a, b = cv2.split(lab)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    l_enhanced = clahe.apply(l)
    enhanced_bgr = cv2.cvtColor(cv2.merge((l_enhanced, a, b)), cv2.COLOR_LAB2BGR)
    return enhanced_bgr

def _extract_name_above_dob(lines: list[str]) -> str:
    non_name_re = re.compile(
        r"(government|india|unique|identification|authority|aadhaar|aadhar|year|birth|yob|dob|date|"
        r"issue|download|male|female|transgender|address|village|mandal|district|state|pin|mobile|"
        r"phone|vid|enrolment|enrollment|care\s+of|son\s+of|daughter\s+of|wife\s+of)",
        re.IGNORECASE
    )
    rel_re = re.compile(r"\b(s\s*/\s*o|d\s*/\s*o|w\s*/\s*o|c\s*/\s*o|so|do|wo|co)\b", re.IGNORECASE)

    def clean_name(line: str) -> str:
        if not line or non_name_re.search(line) or rel_re.search(line) or re.search(r"\d", line):
            return ""
        cleaned = re.sub(r"[^A-Za-z\s\.]", " ", line)
        cleaned = re.sub(r"\s+", " ", cleaned.replace(".", " ")).strip()
        if len(cleaned) < 3 or len(cleaned) > 50 or not re.match(r"^[A-Za-z\s]+$", cleaned):
            return ""
        words = [w for w in cleaned.split(" ") if w]
        if not (1 <= len(words) <= 6) or not any(len(w) >= 3 for w in words):
            return ""
        return cleaned.upper()

    dob_idx = -1
    for i, ln in enumerate(lines):
        if re.search(r"issue\s*date", ln, re.IGNORECASE):
            continue
        if re.search(r"(year\s*of\s*birth|yob|dob|date\s*of\s*birth|birth)", ln, re.IGNORECASE) or \
           re.search(r"\b\d{1,2}[/\-]\d{1,2}[/\-](19\d{2}|20\d{2})\b", ln):
            dob_idx = i
            break

    if dob_idx > 0:
        for i in range(dob_idx - 1, max(-1, dob_idx - 6), -1):
            cand = clean_name(lines[i])
            if cand:
                return cand
    return ""

def _parse_address(lines: list[str]) -> dict:
    full_text = "\n".join(lines)
    upper_text = full_text.upper()

    house_no = ""
    father_name = ""
    village = ""
    mandal = ""
    district = ""

    addr_start = -1
    for i, ln in enumerate(lines):
        if re.match(r"^\s*(to|address)\b", ln, re.IGNORECASE) or \
           re.search(r"\baddress\b\s*[:\-]", ln, re.IGNORECASE) or \
           re.search(r"\b(?:c|s|d|w)\s*/\s*o\b", ln, re.IGNORECASE):
            addr_start = i
            break

    addr_lines = lines[addr_start:addr_start + 8] if addr_start >= 0 else lines
    addr_block = ", ".join(addr_lines)

    co_match = re.search(
        r"\b(?:c\s*/\s*o|s\s*/\s*o|d\s*/\s*o|w\s*/\s*o|care\s+of|son\s+of|daughter\s+of|wife\s+of)\s*[:\-]?\s*([A-Za-z\s\.]{3,40})",
        addr_block,
        re.IGNORECASE
    )
    if co_match:
        raw_father = re.sub(r"[^A-Za-z\s]", " ", co_match.group(1).split(",")[0])
        raw_father = re.sub(r"\s+", " ", raw_father).strip()
        if len(raw_father) >= 3 and raw_father.upper() not in JUNK_WORDS:
            father_name = raw_father.upper()

    hno_match = re.search(r"\b(?:H\.?\s*NO\.?\s*[:\-]?\s*)?(\d{1,4}\s*[\-/]\s*\d{1,4}[A-Za-z0-9/\-]*)\b", addr_block, re.IGNORECASE)
    if hno_match:
        cand = re.sub(r"\s+", "", hno_match.group(1)).upper()
        if not re.match(r"^\d{6}$", cand) and not re.match(r"^(19\d{2}|20\d{2})$", cand):
            house_no = cand

    for d in KNOWN_DISTRICTS:
        if re.search(rf"\b{re.escape(d)}\b", upper_text):
            district = d
            break

    for m in KNOWN_MANDALS:
        if re.search(rf"\b{re.escape(m)}\b", upper_text):
            mandal = m
            break

    cleaned = re.sub(r"^\s*(?:to|address)\s*[:\-]?\s*", "", addr_block, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b(?:c|s|d|w)\s*/\s*o\s*[:\-]?\s*[A-Za-z\s\.]+", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b\d{6}\b", "", cleaned)
    cleaned = re.sub(r"\b(?:TELANGANA|ANDHRA\s*PRADESH|INDIA)\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b\d{2}[/\-]\d{2}[/\-]\d{4}\b", "", cleaned)

    if house_no:
        cleaned = re.sub(re.escape(house_no), "", cleaned, flags=re.IGNORECASE)
    if district:
        cleaned = re.sub(rf"\b{re.escape(district)}\b", "", cleaned, flags=re.IGNORECASE)
    if mandal:
        cleaned = re.sub(rf"\b{re.escape(mandal)}\b", "", cleaned, flags=re.IGNORECASE)

    segments = []
    for seg in re.split(r"[,\n]+", cleaned):
        s = re.sub(r"[^A-Za-z0-9\s\-/]", " ", seg)
        s = re.sub(r"\s+", " ", s).strip()
        if len(s) >= 3 and not s.isdigit() and s.upper() not in JUNK_WORDS:
            segments.append(s.upper())

    if segments:
        village = segments[-1]

    return {
        "house_no": house_no,
        "father_name": father_name,
        "village": village,
        "mandal": mandal,
        "district": district
    }

def run_self_ocr(image_bytes: bytes, scan_type: str = "Aadhar Number") -> dict:
    engine = get_ocr_engine()
    img_bgr = preprocess_image(image_bytes, max_side=1100)

    # 0 డిగ్రీలు ప్రయత్నించడం; సరైన ఫలితం రాకపోతే 90 డిగ్రీలు తిప్పి మళ్లీ చదవడం
    best_lines = []
    for angle in [0, 90]:
        if angle == 90:
            work_img = cv2.rotate(img_bgr, cv2.ROTATE_90_CLOCKWISE)
        else:
            work_img = img_bgr

        result, _ = engine(work_img)
        lines = [item[1].strip() for item in (result or []) if item and len(item) >= 2 and item[1].strip()]
        if lines:
            best_lines = lines
            joined = " ".join(lines)
            if re.search(r"\b\d{4}[\s\-]?\d{4}[\s\-]?\d{4}\b", joined) or \
               re.search(r"\b\d{9,18}\b", joined) or \
               re.search(r"(address|district|mandal|sircilla)", joined, re.IGNORECASE):
                break

    raw_text = "\n".join(best_lines)

    # 1. Numbers extraction
    spaced_12 = []
    all_digit_seqs = []
    for m in re.finditer(r"\b(\d{4})[\s\-]+(\d{4})[\s\-]+(\d{4})\b", raw_text):
        c12 = f"{m.group(1)}{m.group(2)}{m.group(3)}"
        if c12 not in spaced_12:
            spaced_12.append(c12)
        if c12 not in all_digit_seqs:
            all_digit_seqs.append(c12)

    for ln in best_lines:
        compact = re.sub(r"\D", "", ln)
        if len(compact) >= 6 and compact not in all_digit_seqs:
            all_digit_seqs.append(compact)
        for seq in re.findall(r"\d{6,18}", ln):
            if seq not in all_digit_seqs:
                all_digit_seqs.append(seq)

    candidates = all_digit_seqs
    if scan_type in ("Aadhar Number", "Nominee Aadhar"):
        if spaced_12:
            candidates = spaced_12
        else:
            ex12 = [n for n in all_digit_seqs if len(n) == 12]
            if ex12:
                candidates = ex12
    elif scan_type == "Contact Number":
        ex10 = [n for n in all_digit_seqs if len(n) == 10]
        if ex10:
            candidates = ex10
    elif scan_type == "Bank Account Number":
        accs = [n for n in all_digit_seqs if 9 <= len(n) <= 18]
        if accs:
            candidates = accs

    primary_number = candidates[0] if candidates else ""

    # 2. DOB extraction
    dob_str = ""
    for ln in best_lines:
        if re.search(r"issue\s*date", ln, re.IGNORECASE):
            continue
        dm = re.search(r"\b(\d{1,2})[/\-](\d{1,2})[/\-](19\d{2}|20\d{2})\b", ln)
        if dm:
            dob_str = f"{dm.group(1).zfill(2)}/{dm.group(2).zfill(2)}/{dm.group(3)}"
            break
        ym = re.search(r"(?:year\s*of\s*birth|yob)\s*[:\-]?\s*(19\d{2}|20\d{2})", ln, re.IGNORECASE)
        if ym:
            dob_str = ym.group(1)
            break

    # 3. Name & Address
    person_name = _extract_name_above_dob(best_lines)
    addr = _parse_address(best_lines)

    return {
        "number": primary_number,
        "candidates": candidates[:5],
        "name": person_name,
        "dob": dob_str,
        "father_name": addr["father_name"],
        "house_no": addr["house_no"],
        "village": addr["village"],
        "mandal": addr["mandal"],
        "district": addr["district"]
    }
