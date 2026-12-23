"""Step 1 - Download the Olist dataset from the Kaggle API into data/raw.

Uses the public Kaggle API download address (the "cURL" option shown on the
dataset page). The dataset is public, so no Kaggle login or token is needed.
Same result with the Kaggle command-line tool:
    kaggle datasets download -d olistbr/brazilian-ecommerce -p data/raw --unzip
"""
import shutil
import sys
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

RAW = Path(__file__).resolve().parents[1] / "data" / "raw"
URL = "https://www.kaggle.com/api/v1/datasets/download/olistbr/brazilian-ecommerce"
EXPECTED = 9

if len(list(RAW.glob("*.csv"))) >= EXPECTED:
    print("Raw files already downloaded.")
else:
    RAW.mkdir(parents=True, exist_ok=True)
    archive = RAW / "olist.zip"
    try:
        with urllib.request.urlopen(URL, timeout=120) as r, open(archive, "wb") as f:
            shutil.copyfileobj(r, f)
    except urllib.error.HTTPError as e:
        archive.unlink(missing_ok=True)
        sys.exit(f"Kaggle answered {e.code}. If this is 429 (too many requests), wait and run again.")
    with zipfile.ZipFile(archive) as z:
        for name in z.namelist():
            if name.endswith(".csv"):  # keep only the CSV files, flat in data/raw
                (RAW / Path(name).name).write_bytes(z.read(name))
    archive.unlink()

files = sorted(RAW.glob("*.csv"))
for f in files:
    print(f"{f.name:45s} {f.stat().st_size/1e6:7.1f} MB")
if len(files) != EXPECTED:
    sys.exit(f"Expected {EXPECTED} CSV files, found {len(files)}.")
