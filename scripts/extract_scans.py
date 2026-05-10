#!/usr/bin/env python3.11
"""Convert each scanned PDF page to PNG and try pdfplumber text extraction."""
import os, sys
import pdfplumber
from pdf2image import convert_from_path

OUT = "/projects/sandbox/smmz/.tmp_scans"
os.makedirs(OUT, exist_ok=True)

pdfs = [
    "/projects/sandbox/smmz/扫描全能王 2026-5-10 10.04.pdf",
    "/projects/sandbox/smmz/扫描全能王 2026-5-10 10.13.pdf",
]
for idx, pdf in enumerate(pdfs, 1):
    print("=" * 80)
    print(f"PDF #{idx}: {pdf}")
    print("=" * 80)
    # try plain text
    try:
        with pdfplumber.open(pdf) as doc:
            print(f"num pages: {len(doc.pages)}")
            for p, page in enumerate(doc.pages, 1):
                txt = page.extract_text() or ""
                print(f"--- page {p} plain text ({len(txt)} chars) ---")
                print(txt)
    except Exception as e:
        print("pdfplumber err:", e)

    # rasterize
    try:
        imgs = convert_from_path(pdf, dpi=250)
        print(f"rasterized to {len(imgs)} images")
        for p, img in enumerate(imgs, 1):
            out = f"{OUT}/scan_{idx}_p{p}.png"
            img.save(out)
            print(f"  saved {out} ({img.size})")
    except Exception as e:
        print("pdf2image err:", e)
