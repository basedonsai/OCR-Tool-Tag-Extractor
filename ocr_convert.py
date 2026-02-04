#!/usr/bin/env python3
"""
ocr_convert.py - Enhanced OCR extractor for industrial equipment tags / IDs.

Outputs:
  - Raw OCR .txt per file (audit)
  - Excel with separate sheets for Tags and Equipment

Design:
  - Configurable via XML
  - Balanced filtering (not too strict, not too loose)
  - Separate sheets for Tags vs Equipment
"""

import argparse
import datetime
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from statistics import mean
from typing import Dict, List, Optional

from PIL import Image
import pytesseract
from pytesseract import Output
from pdf2image import convert_from_path
import pandas as pd

# ---------- Defaults ----------
DEFAULT_MIN_CONF = 60
FALLBACK_EQUIP_KEYWORDS = ["PUMP", "MOTOR", "DRIVE", "VFD", "MIXER", "TANK", "VALVE", "PANEL", "CUBICLE"]
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp"}
PDF_EXTENSION = ".pdf"
CUSTOM_TESSERACT_CONFIG = ""

# Words that indicate a phrase/sentence (not a tag)
PHRASE_INDICATORS = [
    "the", "a", "an", "for", "with", "and", "or", "but", "to", "of", "in", "on", "at", "by",
    "from", "into", "onto", "about", "over", "under", "shall", "will", "must", "should",
    "ensure", "noted", "please", "provided", "according", "required", "responsible",
    "this", "that", "these", "those", "than", "then", "when", "where", "which", "who"
]

# ---------- Config loader ----------


def load_config_xml(path: Optional[Path]) -> Dict:
    """
    Load XML configuration (patterns, keywords, reject lines, min confidence).
    """
    if not path:
        return {
            "min_conf": DEFAULT_MIN_CONF,
            "patterns": [],
            "equipment_keywords": FALLBACK_EQUIP_KEYWORDS,
            "reject_lines": [],
        }

    try:
        root = ET.parse(path).getroot()
    except Exception as exc:
        raise RuntimeError(f"Failed to parse config XML '{path}': {exc}")

    cfg = {
        "min_conf": int(root.findtext("./OCR/MinConfidence", str(DEFAULT_MIN_CONF))),
        "patterns": [],
        "equipment_keywords": [],
        "reject_lines": [],
    }

    # Patterns
    for p in root.findall("./Patterns/Pattern"):
        name = p.findtext("Name")
        ptype = (p.findtext("Type") or "TAG").upper()
        regex_text = p.findtext("Regex")
        if name and regex_text:
            try:
                compiled = re.compile(regex_text, re.IGNORECASE)
                cfg["patterns"].append({"name": name, "type": ptype, "regex": compiled})
            except re.error as exc:
                raise RuntimeError(f"Invalid regex for pattern '{name}': {exc}")

    # Equipment keywords
    ek = [w.text.strip().upper() for w in root.findall("./EquipmentKeywords/Word") if w.text]
    cfg["equipment_keywords"] = ek if ek else FALLBACK_EQUIP_KEYWORDS

    # Reject lines
    cfg["reject_lines"] = [w.text.strip().upper() for w in root.findall("./RejectLines/Word") if w.text]

    return cfg


# ---------- Helpers ----------


def normalize(s: str) -> str:
    return re.sub(r"\s+", " ", s.strip())


def looks_like_header(line: str) -> bool:
    """
    Heuristic to avoid long title/header lines.
    """
    up = line.upper()
    return (
        len(up) > 60
        and ("GA" in up or "DRAWING" in up or "PACKAGE" in up)
        and not re.search(r"\d{3,}", up)
    )


def is_likely_phrase(text: str) -> bool:
    """
    Check if text looks like a phrase/sentence rather than a tag.
    Returns True if it contains articles, prepositions, or modal verbs.
    """
    text_lower = text.lower()
    # Check for articles or prepositions
    if re.search(r"\b(the|a|an|for|with|and|or|but|to|of|in|on|at|by|from)\b", text_lower):
        return True
    # Check for modal/action words
    if re.search(r"\b(shall|will|must|should|ensure|noted|please|provided|according|required)\b", text_lower):
        return True
    # Check for relative words
    if re.search(r"\b(than|then|when|where|which|who|that|this)\b", text_lower):
        return True
    return False


def is_page_reference(text: str) -> bool:
    """Check if text is a page reference like '1 of 4' or 'Page 1'."""
    if re.match(r"^\d+\s+of\s+\d+$", text.strip(), re.IGNORECASE):
        return True
    if re.match(r"^page\s+\d+$", text.strip(), re.IGNORECASE):
        return True
    return False


def split_chunks(line: str) -> List[str]:
    """
    Split line into chunks using common delimiters.
    """
    parts = re.split(r"\||:|\bAPPLICATION\b|\bCOOLING METHOD\b|\s{2,}| - ", line, flags=re.IGNORECASE)
    return [normalize(p) for p in parts if normalize(p)]


def match_pattern(text: str, patterns: List[Dict]) -> Optional[Dict]:
    """
    Match text against configured patterns.
    Prefer fullmatch, fallback to search.
    """
    t = text.strip()
    if not t:
        return None
    # prefer fullmatch
    for p in patterns:
        if p["regex"].fullmatch(t):
            return p
    # fallback search
    for p in patterns:
        if p["regex"].search(t):
            return p
    return None


# ---------- Extraction ----------


def extract_from_image(img: Image.Image, cfg: Dict) -> List[Dict]:
    """
    Return list of extracted items: dicts with keys {type, value, confidence}.
    """
    data = pytesseract.image_to_data(img, output_type=Output.DICT, config=CUSTOM_TESSERACT_CONFIG)
    n = len(data.get("text", []))

    # reconstruct lines grouped by block/par/line
    lines = {}
    for i in range(n):
        raw = data["text"][i]
        if raw is None or not raw.strip():
            continue
        text = normalize(raw)
        block = data.get("block_num", [0])[i]
        par = data.get("par_num", [0])[i]
        line = data.get("line_num", [0])[i]
        key = (block, par, line)
        lines.setdefault(key, {"words": [], "confs": []})
        lines[key]["words"].append(text)
        try:
            conf_val = float(data.get("conf", [])[i])
            lines[key]["confs"].append(conf_val)
        except Exception:
            pass

    results = []
    min_conf = cfg.get("min_conf", DEFAULT_MIN_CONF)
    patterns = cfg.get("patterns", [])
    equip_keywords = [k.upper() for k in cfg.get("equipment_keywords", FALLBACK_EQUIP_KEYWORDS)]
    reject_lines = [r.upper() for r in cfg.get("reject_lines", [])]

    for info in lines.values():
        line_text = normalize(" ".join(info["words"]))
        if len(line_text) < 2:
            continue
        if looks_like_header(line_text):
            continue
        if any(rp in line_text.upper() for rp in reject_lines):
            continue

        # average confidence for the line
        confs = [c for c in info.get("confs", []) if isinstance(c, (int, float)) and c >= 0]
        avg_conf = mean(confs) if confs else -1.0

        # If avg_conf below threshold, skip whole line
        if avg_conf >= 0 and avg_conf < min_conf:
            continue

        for chunk in split_chunks(line_text):
            if not chunk or len(chunk) < 2:
                continue
            
            # Skip page references and pure numbers
            if is_page_reference(chunk):
                continue
            if re.match(r"^\d+$", chunk.strip()):
                continue
            
            # Skip if it looks like a phrase
            if is_likely_phrase(chunk):
                continue
            
            # Pattern match first
            pat = match_pattern(chunk, patterns)
            if pat:
                results.append({
                    "type": pat["type"],
                    "value": chunk,
                    "confidence": round(avg_conf, 1) if avg_conf >= 0 else None
                })
                continue
            
            # Equipment fallback: must contain keyword and at least one digit
            up = chunk.upper()
            if any(k in up for k in equip_keywords) and re.search(r"\d", chunk):
                # Must not look like a phrase
                if is_likely_phrase(chunk):
                    continue
                # Length check (reasonable equipment name)
                if len(chunk) > 100:
                    continue
                # Must not be just a number with keyword
                if re.match(r"^\d+$", chunk.strip()):
                    continue
                results.append({
                    "type": "EQUIP",
                    "value": chunk,
                    "confidence": round(avg_conf, 1) if avg_conf >= 0 else None
                })

    return results


# ---------- File processing ----------


def process_image(path: Path, out_dir: Path, rows: List[Dict], cfg: Dict):
    print(f"  OCR image: {path.name}")
    try:
        with Image.open(path) as img:
            raw = pytesseract.image_to_string(img, config=CUSTOM_TESSERACT_CONFIG)
            (out_dir / f"{path.stem}_ocr.txt").write_text(raw, encoding="utf-8")
            items = extract_from_image(img, cfg)
    except Exception as exc:
        print(f"  [ERROR] OCR image '{path.name}': {exc}")
        return

    for it in items:
        rows.append({
            "source_file": path.name,
            "page": 1,
            "type": it["type"],
            "value": it["value"],
            "confidence": it["confidence"]
        })
    print(f"  -> Items found: {len(items)}")


def process_pdf(path: Path, out_dir: Path, rows: List[Dict], cfg: Dict):
    print(f"  OCR PDF: {path.name}")
    try:
        pages = convert_from_path(path)
    except Exception as exc:
        print(f"  [ERROR] PDF conversion '{path.name}': {exc}")
        return

    raw_parts = []
    for idx, page in enumerate(pages, start=1):
        try:
            raw = pytesseract.image_to_string(page, config=CUSTOM_TESSERACT_CONFIG)
        except Exception:
            raw = ""
        raw_parts.append(f"\n\n===== Page {idx} =====\n\n{raw}")
        items = extract_from_image(page, cfg)
        for it in items:
            rows.append({
                "source_file": path.name,
                "page": idx,
                "type": it["type"],
                "value": it["value"],
                "confidence": it["confidence"]
            })
        print(f"    Page {idx}: items={len(items)}")

    (out_dir / f"{path.stem}_ocr.txt").write_text("".join(raw_parts), encoding="utf-8")


# ---------- Main ----------


def main():
    parser = argparse.ArgumentParser(description="OCR extractor for equipment tags/IDs; outputs Excel with separate sheets")
    parser.add_argument("--input", required=True, help="Input file or folder (image, PDF, or directory).")
    parser.add_argument("--output", required=True, help="Output folder for generated files.")
    parser.add_argument("--config", default="", help="Path to XML config file (optional).")
    parser.add_argument("--min-conf", type=int, default=None, help="Override min OCR confidence (optional).")
    parser.add_argument("--excel", default="", help="Excel filename (optional).")
    args = parser.parse_args()

    cfg_path = Path(args.config) if args.config else None
    cfg = load_config_xml(cfg_path)
    if args.min_conf is not None:
        cfg["min_conf"] = args.min_conf

    input_path = Path(args.input)
    output_folder = Path(args.output)
    output_folder.mkdir(parents=True, exist_ok=True)

    rows: List[Dict] = []

    files = [input_path] if input_path.is_file() else sorted([p for p in input_path.iterdir() if p.is_file()])
    for f in files:
        print(f"Processing: {f.name}")
        if f.suffix.lower() in IMAGE_EXTENSIONS:
            process_image(f, output_folder, rows, cfg)
        elif f.suffix.lower() == PDF_EXTENSION:
            process_pdf(f, output_folder, rows, cfg)
        else:
            print(f"  [WARN] Skipping unsupported: {f.name}")

    if not rows:
        print("No items extracted.")
        return

    df = pd.DataFrame(rows)
    # deduplicate: keep only one occurrence per (type, value), prefer higher confidence
    df.sort_values(["type", "value", "confidence"], ascending=[True, True, False], inplace=True)
    df = df.drop_duplicates(subset=["type", "value"], keep="first")

    # Separate into Tags and Equipment sheets
    tags_df = df[df["type"].isin(["TAG", "MODEL"])].copy()
    equip_df = df[df["type"] == "EQUIP"].copy()

    # Generate filename with timestamp
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    if args.excel:
        base_name = Path(args.excel).stem
        ext = Path(args.excel).suffix
        excel_name = f"{base_name}_{timestamp}{ext}"
    else:
        excel_name = f"extracted_{timestamp}.xlsx"
    out_path = output_folder / excel_name

    try:
        # Write to Excel with separate sheets
        with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
            if not tags_df.empty:
                tags_df.to_excel(writer, sheet_name='Tags', index=False)
            if not equip_df.empty:
                equip_df.to_excel(writer, sheet_name='Equipment', index=False)
        print(f"\nExcel written: {out_path}")
        print(f"Total Tags: {len(tags_df)}")
        print(f"Total Equipment: {len(equip_df)}")
    except Exception as exc:
        print(f"[ERROR] Failed to write Excel: {exc}")


if __name__ == "__main__":
    main()
