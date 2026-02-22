import os
import re
import uuid
import datetime as dt
from dataclasses import dataclass
from typing import List, Optional, Dict

import numpy as np
import pandas as pd
import sounddevice as sd
from rapidfuzz import process, fuzz
from docx import Document
from docx.shared import Pt
from faster_whisper import WhisperModel

# =========================
# CONFIG
# =========================
COMPANY_NAME_DEFAULT = "ZetaQ Mart"
CURRENCY = "₹"
SAMPLE_RATE = 16000
CHANNELS = 1

# =========================
# NUM WORDS
# =========================
NUM_WORDS = {
    "zero": 0, "one": 1, "a": 1, "an": 1, "two": 2, "three": 3, "four": 4, "five": 5,
    "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
    "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14, "fifteen": 15,
    "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20
}

def word_to_number(token: str) -> Optional[float]:
    token = token.strip().lower()
    if token in NUM_WORDS:
        return float(NUM_WORDS[token])
    try:
        return float(token)
    except ValueError:
        return None

# =========================
# DATA
# =========================
@dataclass
class LineItem:
    name: str
    qty: float
    unit_price: float

    @property
    def amount(self) -> float:
        return self.qty * self.unit_price

def load_price_db(csv_path: str) -> pd.DataFrame:
    df = pd.read_csv(csv_path)
    if "item" not in df.columns or "price" not in df.columns:
        raise ValueError("prices.csv must have columns: item, price")
    df["item"] = df["item"].astype(str).str.strip().str.lower()
    df["price"] = pd.to_numeric(df["price"], errors="coerce")
    if df["price"].isna().any():
        bad = df[df["price"].isna()]
        raise ValueError(f"Some prices are not numeric:\n{bad}")
    return df

# =========================
# AUDIO RECORDING
# =========================
def record_audio(seconds: float, out_wav: str) -> None:
    print(f"🎙️ Recording for {seconds} seconds... Speak now.")
    audio = sd.rec(int(seconds * SAMPLE_RATE), samplerate=SAMPLE_RATE, channels=CHANNELS, dtype="float32")
    sd.wait()
    audio = np.squeeze(audio)

    raw_path = out_wav.replace(".wav", ".raw")
    audio.astype(np.float32).tofile(raw_path)

    cmd = (
        f'ffmpeg -y -f f32le -ar {SAMPLE_RATE} -ac {CHANNELS} '
        f'-i "{raw_path}" "{out_wav}" -loglevel error'
    )
    code = os.system(cmd)
    if os.path.exists(raw_path):
        os.remove(raw_path)
    if code != 0:
        raise RuntimeError("ffmpeg failed to create wav. Is ffmpeg installed and on PATH?")
    print(f"✅ Saved audio: {out_wav}")

# =========================
# SPEECH TO TEXT (OFFLINE)
# =========================
def transcribe_audio(wav_path: str, model_size: str = "small") -> str:
    print("🧠 Loading Whisper model (offline)...")
    model = WhisperModel(model_size, device="cpu", compute_type="int8")
    segments, info = model.transcribe(wav_path, beam_size=5)
    text_parts = [seg.text for seg in segments]
    text = " ".join(text_parts).strip()
    print(f"📝 Transcription: {text}")
    return text

# =========================
# PARSING + MATCHING
# =========================
def normalize_text(s: str) -> str:
    s = s.lower()
    s = re.sub(r"[^a-z0-9\.\s,]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def fuzzy_match_item(query: str, choices: List[str], min_score: int = 80) -> Optional[str]:
    query = query.strip().lower()
    if not query:
        return None
    match = process.extractOne(query, choices, scorer=fuzz.WRatio)
    if match and match[1] >= min_score:
        return match[0]
    return None

def parse_chunk_qty_item(chunk: str, item_choices: List[str]) -> Optional[tuple]:
    """
    Handles:
      "2 rice"
      "two milk"
      "rice 2"
      "milk" (qty=1)
    """
    chunk = chunk.strip()
    if not chunk:
        return None

    tokens = chunk.split()

    # Case: single token -> item only
    if len(tokens) == 1:
        item = fuzzy_match_item(tokens[0], item_choices)
        if item:
            return (1.0, item)
        return None

    # Try "<qty> <item...>"
    q0 = word_to_number(tokens[0])
    if q0 is not None:
        item_text = " ".join(tokens[1:])
        item = fuzzy_match_item(item_text, item_choices)
        if item:
            return (q0, item)

    # Try "<item...> <qty>"
    qlast = word_to_number(tokens[-1])
    if qlast is not None:
        item_text = " ".join(tokens[:-1])
        item = fuzzy_match_item(item_text, item_choices)
        if item:
            return (qlast, item)

    # fallback: attempt match full chunk as item (qty=1)
    item = fuzzy_match_item(chunk, item_choices)
    if item:
        return (1.0, item)

    return None

def extract_line_items(transcript: str, price_df: pd.DataFrame) -> List[LineItem]:
    transcript = normalize_text(transcript)
    items = price_df["item"].tolist()
    price_map: Dict[str, float] = dict(zip(price_df["item"], price_df["price"]))

    # Split by comma and "and"
    chunks = re.split(r",|\band\b", transcript)
    chunks = [c.strip() for c in chunks if c.strip()]

    found: List[LineItem] = []
    for ch in chunks:
        parsed = parse_chunk_qty_item(ch, items)
        if not parsed:
            print(f"⚠️ Could not parse chunk: '{ch}'")
            continue
        qty, item = parsed
        found.append(LineItem(name=item, qty=float(qty), unit_price=float(price_map[item])))

    # Merge duplicates
    merged: Dict[str, LineItem] = {}
    for li in found:
        if li.name in merged:
            merged[li.name].qty += li.qty
        else:
            merged[li.name] = li

    return list(merged.values())

# =========================
# DOCX BILL GENERATION
# =========================
def money(x: float) -> str:
    return f"{CURRENCY}{x:.2f}"

def generate_bill_docx(company_name: str, line_items: List[LineItem], out_path: str) -> None:
    doc = Document()

    # Heading
    h = doc.add_paragraph(company_name)
    h.runs[0].bold = True
    h.runs[0].font.size = Pt(20)

    doc.add_paragraph("INVOICE").runs[0].bold = True

    bill_no = str(uuid.uuid4())[:8].upper()
    now = dt.datetime.now()
    doc.add_paragraph(f"Bill No: {bill_no}")
    doc.add_paragraph(f"Date: {now.strftime('%Y-%m-%d %H:%M')}")

    doc.add_paragraph("")

    # Table
    table = doc.add_table(rows=1, cols=5)
    hdr = table.rows[0].cells
    hdr[0].text = "Item"
    hdr[1].text = "Qty"
    hdr[2].text = "Unit Price"
    hdr[3].text = "Amount"
    hdr[4].text = "Notes"

    subtotal = 0.0
    for li in line_items:
        row = table.add_row().cells
        row[0].text = li.name
        row[1].text = str(li.qty).rstrip("0").rstrip(".")
        row[2].text = money(li.unit_price)
        row[3].text = money(li.amount)
        row[4].text = ""
        subtotal += li.amount

    doc.add_paragraph("")
    total_p = doc.add_paragraph()
    total_run = total_p.add_run(f"Grand Total: {money(subtotal)}")
    total_run.bold = True
    total_run.font.size = Pt(14)

    doc.add_paragraph("")
    doc.add_paragraph("Thank you for your purchase!")

    doc.save(out_path)
    print(f"✅ Saved bill: {out_path}")

# =========================
# MAIN
# =========================
def main():
    import argparse
    ap = argparse.ArgumentParser(description="Voice-to-Bill Demo (offline transcription + docx invoice)")
    ap.add_argument("--db", default="prices.csv", help="Path to prices.csv")
    ap.add_argument("--seconds", type=float, default=6.0, help="Recording length in seconds")
    ap.add_argument("--company", default=COMPANY_NAME_DEFAULT, help="Company name in invoice heading")
    ap.add_argument("--model", default="small", help="Whisper model size: tiny, base, small, medium")
    ap.add_argument("--out", default="invoice.docx", help="Output .docx file name")
    args = ap.parse_args()

    if not os.path.exists(args.db):
        raise FileNotFoundError(f"Database not found: {args.db}")

    price_df = load_price_db(args.db)

    wav_path = "input.wav"
    record_audio(args.seconds, wav_path)
    text = transcribe_audio(wav_path, model_size=args.model)

    line_items = extract_line_items(text, price_df)
    if not line_items:
        print("❌ No items recognized. Try speaking slower and clearly, like: '2 rice, 1 milk, 3 bread'")
        return

    generate_bill_docx(args.company, line_items, args.out)

if __name__ == "__main__":
    main()
