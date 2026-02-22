# Voice-to-Bill (Offline)

Offline demo: Speak items and quantities to generate a bill document.

## Features
- Records audio from microphone
- Offline speech-to-text (Whisper)
- Fuzzy item matching from CSV price database
- Generates Microsoft Word invoice (.docx)
- Custom company name heading

## Example Voice
2 rice, 1 milk, 3 bread

## Setup

python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
brew install ffmpeg

## Run

source .venv/bin/activate
python voice_to_bill.py --seconds 7 --company "ZetaQ Mart" --out "outputs/ZetaQ_invoice.docx"

## Database
Edit: data/prices.csv

Use format:
item,price

## Use Case
Retail shops / Kirana / Voice billing demo.
