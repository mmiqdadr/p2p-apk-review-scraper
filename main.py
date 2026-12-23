# -*- coding: utf-8 -*-
"""
Created on Tue Nov  4 14:23:03 2025

@author: miqda
"""

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Scrape review Google Play untuk banyak APK sekaligus yang ada di file Excel.

- Input  : Updated_List_APK.xlsx
  - Kolom wajib:
        "Alamat APK  Android (com.xxx.xx)"  -> app_id / package
  - Kolom opsional (tapi disarankan):
        "Nama Platform"                     -> nama platform / apk_name

- Output : reviews_all_apk.xlsx
  - Beberapa sheet:
      - Jika total baris <= 1.000.000  -> 1 sheet  : "reviews"
      - Jika > 1.000.000              -> multi-sheet: "reviews_1", "reviews_2", ...
  - Semua APK digabung
  - Kolom tambahan "apk_name"
  - Tanggal (at, replyAt) hanya YYYY-MM-DD
  - Jika satu APK gagal / tidak ada review → dilewati, lanjut ke APK berikutnya

Mode terpisah (dipakai GitHub Actions, satu job per APK):
    python main.py              -> seperti biasa, semua APK sekaligus
    python main.py --list       -> cetak daftar APK (JSON) untuk matrix GitHub Actions
    python main.py --index 3    -> scrape APK urutan ke-3 saja, simpan ke parts/part_3.csv
    python main.py --merge      -> gabungkan semua parts/*.csv menjadi reviews_all_apk.xlsx
"""

import sys
import os
import glob
import json
import time
import re
import math
import socket
import argparse
import csv
import sqlite3
from datetime import datetime

import pandas as pd
from google_play_scraper import reviews, Sort

# ====================== KONFIGURASI ======================

# Nama file Excel yang berisi daftar APK
APK_LIST_FILE = "Updated_List_APK.xlsx"

# Nama file output review
OUTPUT_FILE = "reviews_all_apk.xlsx"

# Bahasa dan negara Play Store
LANG = "id"          # contoh: "id", "en"
COUNTRY = "id"       # contoh: "id", "us"

# Batasan scraping
BATCH_SIZE = 100          # jumlah review per request (maks 200)
MAX_REVIEWS_PER_APP = None   # None = ambil semua review yang tersedia untuk tiap APK

# Jeda antar request (supaya tidak terlalu agresif)
RATE_LIMIT_SEC = 1.0

# Batas waktu per APK dalam menit (None = tanpa batas).
# Di GitHub Actions satu job maksimal 6 jam, jadi berhenti sebelum itu
# dan simpan review yang sudah terkumpul.
MAX_MINUTES_PER_APP = None

# Berapa kali mencoba ulang kalau satu request gagal
MAX_RETRY = 3

# Folder hasil per APK untuk mode terpisah
PARTS_DIR = "parts"

# Urutan kolom di file output
OUTPUT_COLS = [
    "apk_name",
    "reviewId",
    "userName",
    "score",
    "text",
    "at",
    "replyText",
    "replyAt",
    "thumbsUpCount",
    "version",
]
NUMERIC_COLS = ("score", "thumbsUpCount")

# Nama kolom di Excel input
COL_PLATFORM_NAME = "Nama Platform"
COL_APP_ID = "Alamat APK  Android (com.xxx.xx)"

# Batas aman baris per sheet (Excel .xlsx max 1.048.576)
MAX_ROWS_PER_SHEET = 1_000_000

# =========================================================

DANGEROUS_PREFIX = ('=', '+', '-', '@')

# Supaya request yang macet tidak menggantung selamanya
socket.setdefaulttimeout(60)


def normalize_text(val):
    """
    Bersihkan newline/tab berlebih dan lindungi dari formula injection Excel.
    """
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return None
    s = str(val)
    # hapus newline/tab berlebih
    s = re.sub(r'\s+', ' ', s).strip()
    # lindungi jika diawali dengan karakter formula Excel
    if s.startswith(DANGEROUS_PREFIX):
        s = "'" + s
    return s


def to_date_str(dt):
    """
    Ubah datetime ke string tanggal YYYY-MM-DD (tanpa jam).
    Kalau bukan datetime, balikin str(dt).
    """
    if dt is None:
        return None
    try:
        return dt.date().isoformat()
    except Exception:
        return str(dt)


def load_apk_list_from_excel(path):
    """
    Baca daftar APK dari file Excel.
    Mengembalikan list of (app_id, apk_name).
    """
    try:
        df_list = pd.read_excel(path)
    except FileNotFoundError:
        print(f"[FATAL] File Excel '{path}' tidak ditemukan. "
              f"Letakkan {path} di folder yang sama dengan script ini.")
        sys.exit(1)

    if COL_APP_ID not in df_list.columns:
        raise ValueError(
            f"Kolom '{COL_APP_ID}' tidak ditemukan di {path}. "
            f"Kolom yang tersedia: {list(df_list.columns)}"
        )

    has_name = COL_PLATFORM_NAME in df_list.columns

    apk_pairs = []
    for _, row in df_list.iterrows():
        app_id = row[COL_APP_ID]
        if pd.isna(app_id):
            continue
        app_id = str(app_id).strip()
        if not app_id:
            continue

        if has_name:
            apk_name = str(row[COL_PLATFORM_NAME]).strip() or app_id
        else:
            apk_name = app_id

        apk_pairs.append((app_id, apk_name))

    if not apk_pairs:
        raise ValueError(f"Tidak ada app_id valid di file {path}")

    print(f"Ditemukan {len(apk_pairs)} APK di '{path}'")
    return apk_pairs


def fetch_reviews_for_app(app_id, apk_name,
                          lang=LANG,
                          country=COUNTRY,
                          batch=BATCH_SIZE,
                          max_reviews=MAX_REVIEWS_PER_APP,
                          rate_limit=RATE_LIMIT_SEC,
                          max_minutes=MAX_MINUTES_PER_APP):
    """
    Ambil review untuk satu APK.
    Kalau error di awal / tidak ada review → return [].
    Kalau error atau kehabisan waktu di tengah jalan → return review yang sudah terkumpul.
    """
    print(f"\n=== Mulai scrape: {apk_name} ({app_id}) ===")
    sys.stdout.flush()

    all_rows = []
    continuation_token = None
    fetched = 0
    t_start = time.time()

    while True:
        # berhenti kalau sudah melewati batas waktu
        if max_minutes is not None and (time.time() - t_start) > max_minutes * 60:
            print(f"[WAKTU HABIS] {apk_name} dihentikan setelah {max_minutes} menit. "
                  f"Hanya {fetched} review TERBARU yang tersimpan (belum semua).")
            break

        # hitung berapa review yang mau diambil di batch ini
        count = batch
        if max_reviews is not None:
            remain = max_reviews - fetched
            if remain <= 0:
                break
            count = min(count, remain)

        result = None
        last_error = None
        for attempt in range(1, MAX_RETRY + 1):
            try:
                result, continuation_token = reviews(
                    app_id,
                    lang=lang,
                    country=country,
                    sort=Sort.NEWEST,
                    count=count,
                    continuation_token=continuation_token
                )
                last_error = None
                break
            except Exception as e:
                last_error = e
                print(f"[ERROR] Percobaan {attempt}/{MAX_RETRY} gagal untuk {apk_name} ({app_id}): {e}")
                if attempt < MAX_RETRY:
                    time.sleep(10 * attempt)

        if last_error is not None:
            if fetched == 0:
                print("-> Lewati APK ini dan lanjut ke berikutnya.")
                return []
            print(f"-> Berhenti di sini. {fetched} review yang sudah terkumpul tetap disimpan (belum semua).")
            break

        if not result:
            if fetched == 0:
                print(f"Tidak ada review untuk {apk_name} ({app_id}).")
            break

        for r in result:
            all_rows.append({
                "apk_name": apk_name,
                "reviewId": r.get("reviewId"),
                "userName": r.get("userName"),
                "score": r.get("score"),
                "text": r.get("content") or r.get("summary") or "",
                "at": to_date_str(r.get("at")),
                "replyText": r.get("replyContent") or "",
                "replyAt": to_date_str(r.get("repliedAt")),
                "thumbsUpCount": r.get("thumbsUpCount", 0),
                "version": r.get("reviewCreatedVersion") or r.get("version"),
            })
            fetched += 1

        print(f"[{datetime.now().isoformat()}] {apk_name} - total fetched: {fetched} (+{len(result)})")
        sys.stdout.flush()

        if not continuation_token:
            break
        if max_reviews is not None and fetched >= max_reviews:
            break

        time.sleep(rate_limit)

    return all_rows


def save_to_xlsx(df, path):
    """
    Simpan DataFrame ke Excel dengan multi-sheet jika baris > MAX_ROWS_PER_SHEET.
    """
    # urutan kolom yang diinginkan
    cols = [
        "apk_name",
        "reviewId",
        "userName",
        "score",
        "text",
        "at",
        "replyText",
        "replyAt",
        "thumbsUpCount",
        "version",
    ]
    df = df[[c for c in cols if c in df.columns]].copy()

    # normalisasi teks untuk kolom string
    for c in df.columns:
        # pandas versi 3 menyimpan teks sebagai dtype "str", bukan "object"
        if pd.api.types.is_object_dtype(df[c].dtype) or pd.api.types.is_string_dtype(df[c].dtype):
            df[c] = df[c].map(normalize_text)

    # sort berdasarkan tanggal (kalau ada)
    if "at" in df.columns:
        df = df.sort_values("at", ascending=False)

    n_rows = len(df)
    n_sheets = max(1, math.ceil(n_rows / MAX_ROWS_PER_SHEET))

    print(f"\nMenyimpan {n_rows:,} baris ke '{path}' dalam {n_sheets} sheet ...")

    # set lebar kolom
    widths = {
        0: 25,  # apk_name
        1: 22,  # reviewId
        2: 22,  # userName
        3: 8,   # score
        4: 80,  # text
        5: 14,  # at
        6: 80,  # replyText
        7: 14,  # replyAt
        8: 14,  # thumbsUpCount
        9: 14,  # version
    }

    with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
        for i in range(n_sheets):
            start = i * MAX_ROWS_PER_SHEET
            end = min((i + 1) * MAX_ROWS_PER_SHEET, n_rows)
            chunk = df.iloc[start:end]

            if n_sheets == 1:
                sheet_name = "reviews"
            else:
                sheet_name = f"reviews_{i + 1}"

            print(f"  - Sheet {sheet_name}: baris {start + 1} s.d. {end}")
            chunk.to_excel(writer, sheet_name=sheet_name, index=False)

            ws = writer.sheets[sheet_name]
            for idx, col in enumerate(chunk.columns):
                ws.set_column(idx, idx, widths.get(idx, 18))

    print(f"\nSelesai. Tersimpan {n_rows:,} baris ke file '{path}'.")


def print_matrix(apk_pairs):
    """
    Cetak daftar APK sebagai JSON satu baris untuk matrix GitHub Actions.
    """
    include = [{"idx": i, "apk_name": apk_name} for i, (_, apk_name) in enumerate(apk_pairs)]
    print(json.dumps({"include": include}, ensure_ascii=True))


def scrape_one(apk_pairs, index, max_reviews, max_minutes):
    """
    Scrape satu APK saja (urutan ke-index di Excel) dan simpan ke parts/part_<index>.csv.
    """
    if index < 0 or index >= len(apk_pairs):
        print(f"[FATAL] --index {index} di luar daftar (0 s.d. {len(apk_pairs) - 1}).")
        sys.exit(1)

    app_id, apk_name = apk_pairs[index]
    rows = fetch_reviews_for_app(
        app_id=app_id,
        apk_name=apk_name,
        lang=LANG,
        country=COUNTRY,
        batch=BATCH_SIZE,
        max_reviews=max_reviews,
        rate_limit=RATE_LIMIT_SEC,
        max_minutes=max_minutes
    )

    if not rows:
        print(f"-> Tidak ada review / gagal untuk {apk_name} ({app_id}). Tidak ada file yang disimpan.")
        return

    os.makedirs(PARTS_DIR, exist_ok=True)
    out_path = os.path.join(PARTS_DIR, f"part_{index}.csv")
    pd.DataFrame(rows).to_csv(out_path, index=False, encoding="utf-8")
    print(f"Tersimpan {len(rows):,} baris ke '{out_path}'.")


def merge_parts():
    """
    Gabungkan semua parts/*.csv, dedupe, lalu simpan ke Excel.

    Datanya bisa jutaan baris, jadi TIDAK dimuat ke memori sekaligus:
    semua baris ditampung dulu di database SQLite sementara (di disk),
    dedupe dan sort dikerjakan SQLite, lalu ditulis ke Excel baris demi baris.
    """
    files = sorted(glob.glob(os.path.join(PARTS_DIR, "**", "part_*.csv"), recursive=True))
    if not files:
        print(f"[FATAL] Tidak ada file part_*.csv di folder '{PARTS_DIR}'.")
        sys.exit(1)

    db_path = os.path.join(PARTS_DIR, "_merge_tmp.sqlite")
    if os.path.exists(db_path):
        os.remove(db_path)
    con = sqlite3.connect(db_path)
    con.execute("PRAGMA journal_mode = OFF")
    con.execute("PRAGMA synchronous = OFF")
    col_defs = ", ".join(f'"{c}"' for c in OUTPUT_COLS)
    con.execute(f"CREATE TABLE reviews ({col_defs})")
    # dedupe (apk_name, reviewId): baris kembar ditolak saat dimasukkan
    con.execute('CREATE UNIQUE INDEX idx_dedupe ON reviews ("apk_name", "reviewId")')
    insert_sql = (f"INSERT OR IGNORE INTO reviews ({col_defs}) "
                  f"VALUES ({', '.join('?' for _ in OUTPUT_COLS)})")

    print(f"Menggabungkan {len(files)} file dari '{PARTS_DIR}' ...")
    csv.field_size_limit(sys.maxsize)
    total_read = 0
    for f in files:
        n_file = 0
        batch = []
        with open(f, "r", encoding="utf-8", newline="") as fh:
            for row in csv.DictReader(fh):
                batch.append(tuple(csv_value(c, row.get(c)) for c in OUTPUT_COLS))
                n_file += 1
                if len(batch) >= 50_000:
                    con.executemany(insert_sql, batch)
                    batch = []
        if batch:
            con.executemany(insert_sql, batch)
        con.commit()
        total_read += n_file
        print(f"  - {os.path.basename(f)}: {n_file:,} baris")
        sys.stdout.flush()

    n_rows = con.execute("SELECT COUNT(*) FROM reviews").fetchone()[0]
    if n_rows < total_read:
        print(f"Dedupe: {total_read} -> {n_rows} baris (berdasarkan ['apk_name', 'reviewId'])")

    # sort berdasarkan tanggal, terbaru dulu (sama seperti save_to_xlsx)
    cursor = con.execute(f'SELECT {col_defs} FROM reviews ORDER BY "at" DESC, rowid')
    save_rows_to_xlsx(cursor, n_rows, OUTPUT_FILE)

    con.close()
    os.remove(db_path)


def csv_value(col, val):
    """
    Ubah nilai dari CSV: kosong -> None, score / thumbsUpCount -> angka.
    """
    if val is None or val == "":
        return None
    if col in NUMERIC_COLS:
        try:
            num = float(val)
            return int(num) if num.is_integer() else num
        except ValueError:
            return val
    return val


def save_rows_to_xlsx(rows, n_rows, path):
    """
    Sama seperti save_to_xlsx, tetapi menulis baris demi baris (hemat memori).
    rows = iterator berisi tuple dengan urutan kolom OUTPUT_COLS.
    """
    import xlsxwriter

    n_sheets = max(1, math.ceil(n_rows / MAX_ROWS_PER_SHEET))
    print(f"\nMenyimpan {n_rows:,} baris ke '{path}' dalam {n_sheets} sheet ...")
    sys.stdout.flush()

    # constant_memory: tiap baris langsung ditulis ke disk, tidak ditahan di memori
    wb = xlsxwriter.Workbook(path, {
        "constant_memory": True,
        "strings_to_formulas": False,
        "strings_to_urls": False,
        "strings_to_numbers": False,
    })
    wb.use_zip64()
    header_fmt = wb.add_format({"bold": True, "border": 1, "align": "center", "valign": "top"})
    widths = [25, 22, 22, 8, 80, 14, 80, 14, 14, 14]

    ws = None
    row_in_sheet = 0
    sheet_no = 0
    written = 0
    for row in rows:
        if ws is None or row_in_sheet >= MAX_ROWS_PER_SHEET:
            sheet_no += 1
            sheet_name = "reviews" if n_sheets == 1 else f"reviews_{sheet_no}"
            start = written + 1
            end = min(written + MAX_ROWS_PER_SHEET, n_rows)
            print(f"  - Sheet {sheet_name}: baris {start} s.d. {end}")
            sys.stdout.flush()
            ws = wb.add_worksheet(sheet_name)
            for idx in range(len(OUTPUT_COLS)):
                ws.set_column(idx, idx, widths[idx] if idx < len(widths) else 18)
            for idx, col in enumerate(OUTPUT_COLS):
                ws.write_string(0, idx, col, header_fmt)
            row_in_sheet = 0

        for idx, val in enumerate(row):
            if val is None:
                continue
            if isinstance(val, (int, float)):
                ws.write_number(row_in_sheet + 1, idx, val)
            else:
                text = normalize_text(val)
                if text:
                    ws.write_string(row_in_sheet + 1, idx, text)
        row_in_sheet += 1
        written += 1

    wb.close()
    print(f"\nSelesai. Tersimpan {written:,} baris ke file '{path}'.")


def parse_args():
    parser = argparse.ArgumentParser(description="Scrape review Google Play untuk banyak APK.")
    parser.add_argument("--list", action="store_true",
                        help="cetak daftar APK (JSON) untuk matrix GitHub Actions")
    parser.add_argument("--index", type=int, default=None,
                        help="scrape satu APK saja, urutan ke-N di Excel (mulai dari 0)")
    parser.add_argument("--merge", action="store_true",
                        help="gabungkan parts/*.csv menjadi satu Excel")
    parser.add_argument("--max-reviews", default="",
                        help="maks review per APK (kosong = pakai MAX_REVIEWS_PER_APP)")
    parser.add_argument("--max-minutes", default="",
                        help="batas waktu per APK dalam menit (kosong = pakai MAX_MINUTES_PER_APP)")
    return parser.parse_args()


def main():
    args = parse_args()
    max_reviews = int(args.max_reviews) if str(args.max_reviews).strip() else MAX_REVIEWS_PER_APP
    max_minutes = float(args.max_minutes) if str(args.max_minutes).strip() else MAX_MINUTES_PER_APP

    if args.merge:
        merge_parts()
        return

    if args.list:
        # print "Ditemukan ..." dialihkan ke stderr supaya stdout hanya berisi JSON
        stdout = sys.stdout
        sys.stdout = sys.stderr
        apk_pairs = load_apk_list_from_excel(APK_LIST_FILE)
        sys.stdout = stdout
        print_matrix(apk_pairs)
        return

    if args.index is not None:
        apk_pairs = load_apk_list_from_excel(APK_LIST_FILE)
        scrape_one(apk_pairs, args.index, max_reviews, max_minutes)
        return

    print("=== CONFIG ===")
    print("Excel APK list :", APK_LIST_FILE)
    print("Output file    :", OUTPUT_FILE)
    print("Lang           :", LANG)
    print("Country        :", COUNTRY)
    print("Batch size     :", BATCH_SIZE)
    print("Max per app    :", max_reviews)
    print("Rate (sec)     :", RATE_LIMIT_SEC)
    print("Max rows/sheet :", MAX_ROWS_PER_SHEET)
    print("================\n")

    # 1) Baca daftar APK dari Excel
    apk_pairs = load_apk_list_from_excel(APK_LIST_FILE)

    # 2) Loop setiap APK dan kumpulkan semua review
    all_rows = []
    for app_id, apk_name in apk_pairs:
        rows = fetch_reviews_for_app(
            app_id=app_id,
            apk_name=apk_name,
            lang=LANG,
            country=COUNTRY,
            batch=BATCH_SIZE,
            max_reviews=max_reviews,
            rate_limit=RATE_LIMIT_SEC,
            max_minutes=max_minutes
        )

        if not rows:
            print(f"-> Tidak ada review / gagal untuk {apk_name} ({app_id}). Lanjut ke APK berikutnya.\n")
            continue

        all_rows.extend(rows)

    if not all_rows:
        print("\nTidak ada review yang berhasil dikumpulkan dari semua APK.")
        return

    # 3) Gabungkan ke DataFrame
    df = pd.DataFrame(all_rows)

    # Deduplikasi (apk_name, reviewId) kalau memungkinkan
    if "reviewId" in df.columns:
        subset = ["reviewId"]
        if "apk_name" in df.columns:
            subset = ["apk_name", "reviewId"]
        before = len(df)
        df = df.drop_duplicates(subset=subset)
        after = len(df)
        if after < before:
            print(f"Dedupe: {before} -> {after} baris (berdasarkan {subset})")

    # 4) Simpan ke Excel (multi-sheet jika perlu)
    save_to_xlsx(df, OUTPUT_FILE)


if __name__ == "__main__":
    main()
