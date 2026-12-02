# ocr_engine.py
import re
import io
from PIL import Image, ImageOps

def prepare_image_bytes(image_bytes: bytes, max_side: int = 1024) -> Image.Image:
    """మెమొరీ సేఫ్‌గా ఇమేజ్ ఓపెన్ చేసి, orientation సరిచేసి, సైజు తగ్గిస్తుంది."""
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img)  # ఫోటో తిరిగి ఉంటే సరిచేస్తుంది
    if img.mode != "RGB":
        img = img.convert("RGB")

    w, h = img.size
    longest = max(w, h)
    if longest > max_side:
        scale = max_side / float(longest)
        img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)

    return img

def clean_digits(val: str) -> str:
    return re.sub(r"\D", "", val or "")

def extract_fields_from_text(raw_text: str, scan_type: str = "Aadhar Number") -> dict:
    """OCR నుండి వచ్చిన టెక్స్ట్ నుండి అవసరమైన ఫీల్డ్స్ వేరు చేస్తుంది."""
    text = raw_text or ""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    # 12-digit numbers (4-4-4 లేదా continuous 12 digits)
    id_candidates = []
    for m in re.finditer(r"\b(\d{4})[\s\-]?(\d{4})[\s\-]?(\d{4})\b", text):
        num12 = f"{m.group(1)}{m.group(2)}{m.group(3)}"
        if num12 not in id_candidates:
            id_candidates.append(num12)

    # 10-digit mobile numbers
    mobiles = re.findall(r"\b([6-9]\d{9})\b", re.sub(r"\D", " ", text))

    # Date (DD/MM/YYYY లేదా DD-MM-YYYY)
    dob = ""
    for ln in lines:
        if "issue" in ln.lower():
            continue
        dm = re.search(r"\b(\d{1,2}[\/\-]\d{1,2}[\/\-](?:19\d{2}|20\d{2}))\b", ln)
        if dm:
            dob = dm.group(1).replace("-", "/")
            break

    primary_number = ""
    if scan_type == "Contact Number" and mobiles:
        primary_number = mobiles[0]
    elif id_candidates:
        primary_number = id_candidates[0]

    return {
        "number": primary_number,
        "id_number": id_candidates[0] if id_candidates else "",
        "mobile": mobiles[0] if mobiles else "",
        "dob": dob,
        "raw_lines": lines[:25]
    }
