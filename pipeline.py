"""
Form Digitizer: handwritten paper forms -> validated Excel sheet.

Pipeline:
  1. ingest      photos (jpg/png/webp) and PDFs (one page = one form)
  2. preprocess  fix rotation, grayscale, deskew, boost contrast, resize
  3. extract     Gemini vision model returns JSON {field: {value, confidence}}
  4. validate    types, ranges, choices, patterns, required fields
  5. export      Excel: Data sheet (flagged cells coloured) + Review sheet

Usage:
  python pipeline.py scans/ -o output.xlsx            # real run (needs GEMINI_API_KEY)
  python pipeline.py scans/ -o output.xlsx --mock     # dry run, no API calls

Results per page are cached in .cache/ so a run that hits the free-tier daily
limit can simply be re-run tomorrow and continues where it stopped.
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import os
import random
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import cv2
import numpy as np
import yaml
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

IMAGE_EXT = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # low confidence
RED = PatternFill("solid", fgColor="F8CBAD")      # invalid / missing
HEADER = PatternFill("solid", fgColor="1F4E78")

# ----------------------------------------------------------------------------------------- ingest
@dataclass
class Page:
    source: str          # file name (+ page number for PDFs)
    image: np.ndarray    # BGR image


def load_pages(folder: Path) -> list[Page]:
    pages: list[Page] = []
    for path in sorted(folder.iterdir()):
        ext = path.suffix.lower()
        if ext in IMAGE_EXT:
            img = cv2.imdecode(np.fromfile(str(path), np.uint8), cv2.IMREAD_COLOR)
            if img is None:
                print(f"  ! could not read {path.name}, skipped")
                continue
            pages.append(Page(path.name, img))
        elif ext == ".pdf":
            import pymupdf
            doc = pymupdf.open(path)
            for i, pg in enumerate(doc, 1):
                pix = pg.get_pixmap(dpi=200)
                arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w, pix.n)
                img = cv2.cvtColor(arr, cv2.COLOR_RGBA2BGR if pix.n == 4 else cv2.COLOR_RGB2BGR)
                pages.append(Page(f"{path.name} p{i}", img))
    return pages


# ------------------------------------------------------------------------------------------- preprocess
def deskew(gray: np.ndarray) -> np.ndarray:
    """Straighten a slightly tilted scan (only corrects small angles)."""
    inv = cv2.bitwise_not(gray)
    thr = cv2.threshold(inv, 0, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)[1]
    coords = np.column_stack(np.where(thr > 0))
    if len(coords) < 500:
        return gray
    angle = cv2.minAreaRect(coords)[-1]
    angle = -(90 + angle) if angle < -45 else -angle
    if angle > 45:
        angle -= 90
    if abs(angle) < 0.3 or abs(angle) > 10:
        return gray
    h, w = gray.shape
    m = cv2.getRotationMatrix2D((w // 2, h // 2), angle, 1.0)
    return cv2.warpAffine(gray, m, (w, h), flags=cv2.INTER_CUBIC,
                          borderMode=cv2.BORDER_REPLICATE)


def preprocess(img: np.ndarray, max_side: int) -> np.ndarray:
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    h, w = gray.shape
    scale = max_side / max(h, w)
    if scale < 1:
        gray = cv2.resize(gray, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_AREA)
    gray = deskew(gray)
    # Even out shadows and faint pen strokes. Keep grayscale (not pure B/W):
    # vision models read handwriting better with the tonal detail kept.
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    return clahe.apply(gray)


def to_jpeg_bytes(gray: np.ndarray) -> bytes:
    ok, buf = cv2.imencode(".jpg", gray, [cv2.IMWRITE_JPEG_QUALITY, 90])
    if not ok:
        raise RuntimeError("JPEG encode failed")
    return buf.tobytes()


# ----------------------------------------------------------------------------------------------extract
def build_schema(fields: list[dict]) -> dict:
    """JSON schema: every field -> {value, confidence}. Flat on purpose
    (Gemini rejects schemas that are too deep or branchy)."""
    props = {}
    for f in fields:
        desc = f.get("description", f["name"]).rstrip(".") + "."
        if f["type"] == "choice":
            desc += f" One of: {', '.join(f['choices'])}."
        if f["type"] == "date":
            desc += " Return as YYYY-MM-DD."
        props[f["name"]] = {
            "type": "object",
            "properties": {
                "value": {"type": ["string", "null"], "description": desc},
                "confidence": {"type": "number",
                               "description": "0 to 1: how sure you are you read it correctly"},
            },
            "required": ["value", "confidence"],
        }
    return {"type": "object", "properties": props, "required": list(props)}


def build_prompt(cfg: dict) -> str:
    return (
        "You are a careful data-entry clerk transcribing a handwritten paper form.\n"
        f"Form: {cfg.get('form_description', '').strip()}\n\n"
        "Rules:\n"
        "- Copy exactly what is written; do not guess or invent values.\n"
        "- If a field is blank, set value to null and confidence to 1.\n"
        "- If writing is illegible, give your best reading and a LOW confidence (<0.5).\n"
        "- Numbers: digits only, no commas or currency symbols.\n"
        "- Dates: convert to YYYY-MM-DD (forms are day/month/year unless clearly otherwise).\n"
    )


class RateLimiter:
    def __init__(self, rpm: int):
        self.gap = 60.0 / max(rpm, 1)
        self.last = 0.0

    def wait(self):
        delay = self.last + self.gap - time.monotonic()
        if delay > 0:
            time.sleep(delay)
        self.last = time.monotonic()


class GeminiExtractor:
    def __init__(self, cfg: dict):
        from google import genai
        key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
        if not key:
            sys.exit("Set GEMINI_API_KEY first (free key: https://aistudio.google.com/api-keys)")
        self.client = genai.Client(api_key=key)
        self.model = cfg["model"]
        self.schema = build_schema(cfg["fields"])
        self.prompt = build_prompt(cfg)
        self.limiter = RateLimiter(cfg.get("requests_per_minute", 8))

    def extract(self, jpeg: bytes) -> dict:
        for attempt in range(5):
            self.limiter.wait()
            try:
                inter = self.client.interactions.create(
                    model=self.model,
                    input=[
                        {"type": "image", "mime_type": "image/jpeg",
                         "data": base64.b64encode(jpeg).decode()},
                        {"type": "text", "text": self.prompt},
                    ],
                    response_format={"type": "text", "mime_type": "application/json",
                                     "schema": self.schema},
                )
                return json.loads(inter.output_text)
            except Exception as e:  # noqa: BLE001
                msg = str(e)
                if "429" in msg or "RESOURCE_EXHAUSTED" in msg:
                    if "per day" in msg.lower() or "PerDay" in msg:
                        raise DailyQuotaHit(msg) from e
                    wait = 2 ** attempt * 10
                    print(f"  rate limited, waiting {wait}s")
                    time.sleep(wait)
                    continue
                if attempt < 2 and ("500" in msg or "503" in msg or "timeout" in msg.lower()):
                    time.sleep(5)
                    continue
                raise
        raise RuntimeError("gave up after repeated rate limits")


class DailyQuotaHit(Exception):
    pass


class MockExtractor:
    """Fake extractor for testing the pipeline without an API key."""
    def __init__(self, cfg: dict):
        self.fields = cfg["fields"]

    def extract(self, jpeg: bytes) -> dict:
        rnd = random.Random(hashlib.md5(jpeg).hexdigest())
        sample = {"date": "2026-11-03", "customer_name": "Jane Wanjiru", "phone": "0712345678",
                  "item": "Maize flour 2kg", "quantity": "3", "amount_kes": "690",
                  "payment_method": "M-Pesa", "notes": None}
        out = {}
        for f in self.fields:
            val = sample.get(f["name"], "sample")
            conf = round(rnd.uniform(0.55, 0.99), 2)
            if rnd.random() < 0.15 and f["type"] in ("integer", "number"):
                val = "l2O"  # simulate a misread
            out[f["name"]] = {"value": val, "confidence": conf}
        return out


# ----------------------------------------------------------------------------------------------- validate
@dataclass
class Cell:
    value: object
    confidence: float
    issues: list[str] = field(default_factory=list)


def parse_date(s: str) -> date:
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d.%m.%Y"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError


def validate(raw: dict, cfg: dict) -> dict[str, Cell]:
    threshold = cfg.get("confidence_threshold", 0.8)
    row: dict[str, Cell] = {}
    for f in cfg["fields"]:
        item = raw.get(f["name"]) or {}
        val = item.get("value")
        conf = float(item.get("confidence") or 0)
        cell = Cell(val, conf)
        if val in (None, ""):
            cell.value = None
            if f.get("required"):
                cell.issues.append("required but empty")
        else:
            sval = str(val).strip()
            try:
                t = f["type"]
                if t == "integer":
                    cell.value = int(float(sval.replace(",", "")))
                elif t == "number":
                    cell.value = float(sval.replace(",", ""))
                elif t == "date":
                    cell.value = parse_date(sval)
                elif t == "choice":
                    match = [c for c in f["choices"] if c.lower() == sval.lower()]
                    if not match:
                        cell.issues.append(f"not one of {f['choices']}")
                    else:
                        cell.value = match[0]
                else:
                    cell.value = sval
            except ValueError:
                cell.issues.append(f"not a valid {f['type']}")
            if isinstance(cell.value, (int, float)) and not cell.issues:
                if "min" in f and cell.value < f["min"]:
                    cell.issues.append(f"below min {f['min']}")
                if "max" in f and cell.value > f["max"]:
                    cell.issues.append(f"above max {f['max']}")
            if "pattern" in f and not cell.issues and not re.match(f["pattern"], sval):
                cell.issues.append("format looks wrong")
        if conf < threshold and cell.value is not None:
            cell.issues.append(f"low confidence {conf:.2f}")
        row[f["name"]] = cell
    return row


# ------------------------------------------------------------------------------------- export
def write_excel(rows: list[tuple[str, dict[str, Cell]]], cfg: dict, out: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    names = [f["name"] for f in cfg["fields"]]
    headers = ["source_file"] + names + ["needs_review"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER
    review = wb.create_sheet("Review")
    review.append(["source_file", "field", "value", "issue"])
    for c in review[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEADER

    for r, (src, row) in enumerate(rows, start=2):
        ws.cell(r, 1, src)
        flagged = False
        for col, name in enumerate(names, start=2):
            cell = row[name]
            xl = ws.cell(r, col, cell.value)
            if isinstance(cell.value, date):
                xl.number_format = "yyyy-mm-dd"
            if cell.issues:
                flagged = True
                hard = any(not i.startswith("low confidence") for i in cell.issues)
                xl.fill = RED if hard else YELLOW
                xl.comment = Comment("; ".join(cell.issues), "digitizer")
                for issue in cell.issues:
                    review.append([src, name, str(cell.value), issue])
        ws.cell(r, len(headers), "YES" if flagged else "")

    for sheet in (ws, review):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for i, col in enumerate(sheet.columns, start=1):
            width = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 45)
    wb.save(out)


# -----------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Handwritten forms -> Excel")
    ap.add_argument("folder", type=Path, help="folder of scans/photos/PDFs")
    ap.add_argument("-o", "--output", type=Path, default=Path("output.xlsx"))
    ap.add_argument("-c", "--config", type=Path, default=Path(__file__).with_name("config.yaml"))
    ap.add_argument("--mock", action="store_true", help="no API calls, fake data")
    ap.add_argument("--save-preprocessed", action="store_true",
                    help="write cleaned images to .cache/images to inspect them")
    args = ap.parse_args()

    cfg = yaml.safe_load(args.config.read_text(encoding="utf-8"))
    cache = Path(".cache")
    (cache / "results").mkdir(parents=True, exist_ok=True)
    extractor = MockExtractor(cfg) if args.mock else GeminiExtractor(cfg)

    pages = load_pages(args.folder)
    if not pages:
        sys.exit(f"No images or PDFs found in {args.folder}")
    print(f"{len(pages)} page(s) found")

    rows, pending = [], 0
    for i, page in enumerate(pages, 1):
        clean = preprocess(page.image, cfg.get("max_image_side", 2000))
        jpeg = to_jpeg_bytes(clean)
        key = hashlib.sha256(jpeg + cfg["model"].encode() + (b"m" if args.mock else b"")).hexdigest()[:16]
        cpath = cache / "results" / f"{key}.json"
        if args.save_preprocessed:
            (cache / "images").mkdir(exist_ok=True)
            cv2.imwrite(str(cache / "images" / f"{i:04d}.jpg"), clean)
        if cpath.exists():
            raw = json.loads(cpath.read_text())
            print(f"[{i}/{len(pages)}] {page.source}: cached")
        else:
            try:
                raw = extractor.extract(jpeg)
            except DailyQuotaHit:
                pending = len(pages) - i + 1
                print(f"Daily free-tier limit reached. {pending} page(s) left; run again tomorrow.")
                break
            except Exception as e:  # noqa: BLE001
                print(f"[{i}/{len(pages)}] {page.source}: FAILED ({e})")
                continue
            cpath.write_text(json.dumps(raw))
            print(f"[{i}/{len(pages)}] {page.source}: extracted")
        rows.append((page.source, validate(raw, cfg)))

    write_excel(rows, cfg, args.output)
    flagged = sum(any(c.issues for c in r.values()) for _, r in rows)
    print(f"\nSaved {args.output}: {len(rows)} row(s), {flagged} need review"
          + (f", {pending} still pending" if pending else ""))


if __name__ == "__main__":
    main()
