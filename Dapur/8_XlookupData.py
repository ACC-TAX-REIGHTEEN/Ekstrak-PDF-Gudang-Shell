import pandas as pd
import openpyxl
import glob
import os
import re
from datetime import date, datetime


DATE_FORMATS = (
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%Y/%m/%d",
    "%Y.%m.%d",
)


def parse_date_to_str(date_val):
    if date_val is None or pd.isna(date_val):
        return None
    if isinstance(date_val, (datetime, date)):
        return date_val.strftime("%d/%m/%Y")
    s = str(date_val).strip()
    if not s or s.lower() in ("nan", "nat", "none"):
        return None
    s_part = s.split(" ")[0].split("T")[0].strip()
    for fmt in DATE_FORMATS:
        try:
            dt_obj = datetime.strptime(s_part, fmt)
            return dt_obj.strftime("%d/%m/%Y")
        except ValueError:
            continue
    try:
        num_val = float(s)
        if 20000 < num_val < 80000:
            dt_obj = pd.to_datetime(num_val, unit="D", origin="1899-12-30")
            return dt_obj.strftime("%d/%m/%Y")
    except ValueError:
        pass
    try:
        dt_obj = pd.to_datetime(s, dayfirst=True)
        return dt_obj.strftime("%d/%m/%Y")
    except Exception:
        return None


def format_date_source(date_val):
    return parse_date_to_str(date_val)


def format_date_target(date_val):
    return parse_date_to_str(date_val)


def parse_float(val):
    if val is None or pd.isna(val) or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none"):
        return None
    try:
        return float(s)
    except ValueError:
        pass
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif s.count(",") > 1:
        s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def clean_no_fp(val):
    if val is None or pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none"):
        return None
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def normalize_col(col_name):
    s = str(col_name).strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"\s*/\s*", "/", s)
    return s


def resolve_source_columns(columns):
    norm_pairs = [(normalize_col(c), c) for c in columns]

    def pick(exact_list, fallback_fn):
        for candidate in exact_list:
            for nc, orig in norm_pairs:
                if nc == candidate:
                    return orig
        for nc, orig in norm_pairs:
            if fallback_fn(nc):
                return orig
        return None

    col_date = pick(
        ["tanggal faktur pajak", "tgl faktur pajak", "tgl fp", "tanggal fp", "tanggal faktur"],
        lambda nc: ("tanggal" in nc or "tgl" in nc) and "faktur" in nc
    )
    col_dpp = pick(
        ["harga jual/penggantian/dpp", "harga jual/penggantian", "dpp", "tax base"],
        lambda nc: (
            (nc.startswith("harga jual") and "nilai lain" not in nc)
            or ("dpp" in nc and "nilai lain" not in nc)
        )
    )
    col_no_fp = pick(
        ["nomor faktur pajak", "no faktur pajak", "no. faktur pajak", "nomor fp", "no fp", "no. fp"],
        lambda nc: ("nomor" in nc or "no" in nc) and "faktur pajak" in nc
    )
    return col_date, col_dpp, col_no_fp


def read_source_excel(filepath):
    engines = ["calamine", "openpyxl"]
    last_error = None
    for engine in engines:
        try:
            with pd.ExcelFile(filepath, engine=engine) as xl:
                sheet_match = next(
                    (s for s in xl.sheet_names if str(s).strip().lower() == "data"),
                    xl.sheet_names[0]
                )
                df = pd.read_excel(xl, sheet_name=sheet_match, dtype=str)
            return df, engine, sheet_match
        except Exception as e:
            last_error = e
            if engine == "calamine":
                print(f"--> Gagal membaca dengan engine calamine ({e}), menggunakan fallback openpyxl...")
    raise last_error


print("--> Memulai proses...")

source_files = glob.glob("data_export_*.xlsx")
if not source_files:
    source_files = glob.glob("data_export*.xlsx")
if not source_files:
    source_files = glob.glob("data.xlsx")

if not source_files:
    print("--> Error: File data_export_.....xlsx atau data.xlsx tidak ditemukan.")
    exit()

source_file = source_files[0]
print(f"--> File sumber ditemukan: {source_file}")

try:
    df_source, used_engine, used_sheet = read_source_excel(source_file)
    print(f"--> File sumber dibaca dengan engine '{used_engine}' pada sheet '{used_sheet}'.")
except Exception as e:
    print(f"--> Error saat membaca file sumber: {e}")
    exit()

col_date, col_dpp, col_no_fp = resolve_source_columns(df_source.columns)
if not col_date or not col_dpp or not col_no_fp:
    print(f"--> Error: Kolom wajib tidak lengkap di {source_file}.")
    print(f"--> Kolom tersedia: {list(df_source.columns)}")
    exit()

print(f"--> Pemetaan kolom sumber: Tanggal='{col_date}', DPP='{col_dpp}', No FP='{col_no_fp}'")

lookup_data = {}

print("--> Membuat indeks data dari file sumber (Sistem Antrean)...")
for _, row in df_source.iterrows():
    raw_date = row.get(col_date)
    dpp_val = row.get(col_dpp)
    no_fp = row.get(col_no_fp)

    clean_date = format_date_source(raw_date)
    dpp_float = parse_float(dpp_val)
    no_fp_clean = clean_no_fp(no_fp)

    if clean_date and dpp_float is not None and no_fp_clean is not None:
        key = (clean_date, dpp_float)

        if key not in lookup_data:
            lookup_data[key] = []

        lookup_data[key].append(no_fp_clean)

target_filename = "Hasil_Ekstrak_temp.xlsx"
if not os.path.exists(target_filename):
    print(f"--> Error: File {target_filename} tidak ditemukan.")
    exit()

print(f"--> Membuka file target: {target_filename}")
wb = openpyxl.load_workbook(target_filename)

for sheet in wb.worksheets:
    print(f"--> Memproses Sheet: {sheet.title}")

    headers = {}
    for cell in sheet[1]:
        if cell.value is not None:
            headers[str(cell.value).strip()] = cell.column

    if "Tanggal" not in headers or "DPP" not in headers or "No FP" not in headers:
        print(f"--> Lewati Sheet {sheet.title}: Kolom yang dibutuhkan tidak lengkap.")
        continue

    col_tanggal = headers["Tanggal"]
    col_dpp_target = headers["DPP"]
    col_no_fp_target = headers["No FP"]

    match_count = 0

    for row in sheet.iter_rows(min_row=2):
        cell_tanggal = row[col_tanggal - 1]
        cell_dpp = row[col_dpp_target - 1]
        cell_no_fp = row[col_no_fp_target - 1]

        val_tanggal = cell_tanggal.value
        val_dpp = cell_dpp.value

        if val_tanggal is not None and val_dpp is not None:
            target_date_str = format_date_target(val_tanggal)
            target_dpp_float = parse_float(val_dpp)
            if not target_date_str or target_dpp_float is None:
                continue

            search_key = (target_date_str, target_dpp_float)

            if search_key in lookup_data and len(lookup_data[search_key]) > 0:
                found_no_fp = lookup_data[search_key].pop(0)
                cell_no_fp.value = found_no_fp
                match_count += 1

    print(f"--> Selesai memproses {sheet.title}. Ditemukan {match_count} kecocokan.")

print("--> Menyimpan file...")
wb.save(target_filename)
print("--> Selesai. Data berhasil disimpan dengan metode ticketing.")
