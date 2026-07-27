from __future__ import annotations

import argparse
import csv
import os
import re
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook


BASE_DIR = Path(__file__).resolve().parent

DEFAULT_ADHOC_INPUT = BASE_DIR / "Adhoc_Master_Mapping_v2_append_unmatched_master_FULL_with_ahu_city_province.xlsx"
DEFAULT_PARSED_ADDRESS = BASE_DIR / "adhoc_address_parsed_output.csv"
DEFAULT_IDX_MASTER = BASE_DIR / "Master_LOV_IDX_20260630_WithChild.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "employer_profile.csv"
DEFAULT_OWNERSHIP_OUTPUT = BASE_DIR / "employer_ownership_profile.csv"
DEFAULT_LOG = BASE_DIR / "build_employer_profile_csv.log"

ADHOC_SHEET = "Adhoc Mapping"
IDX_BASE_SHEET = "Base Child"
IDX_SHAREHOLDER_SHEET = "Shareholder Child"

OUTPUT_COLUMNS = [
    "employer_id",
    "group_id",
    "nob_id",
    "cif",
    "employer_name",
    "employer_code",
    "stock_code",
    "ipo_date",
    "sector",
    "sub_sector",
    "industry",
    "sub_industry",
    "kbli",
    "is_top_1000",
    "is_pks",
    "tier",
    "group_name",
    "primary_email",
    "primary_contact_no",
    "cl_account",
    "cl_loan_type",
    "shareholder_count",
    "top_shareholder_name",
    "top_shareholder_percentage",
    "account_count",
    "address_postcode",
    "address_rt",
    "address_rw",
    "address_detail",
    "address_village",
    "address_district",
    "address_city",
    "address_province",
    "is_primary_address",
    "snapshot_date",
]

OWNERSHIP_COLUMNS = [
    "stakeholder_id",
    "employer_id",
    "employer_name",
    "stock_code",
    "group_name",
    "sector",
    "shareholder_type",
    "stakeholder_name",
    "ownership_amount",
    "ownership_percentage",
    "designation",
    "snapshot_date",
]

LOG_PATH: Path | None = None


def setup_logging(path: str | None) -> None:
    global LOG_PATH
    LOG_PATH = Path(path) if path else None
    if LOG_PATH is None:
        return
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    with LOG_PATH.open("w", encoding="utf-8") as handle:
        handle.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] Log started\n")


def log(message: str) -> None:
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    print(line, flush=True)
    if LOG_PATH is not None:
        with LOG_PATH.open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")


def clean(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ").strip())


def normalize_header(value) -> str:
    return clean(value).casefold()


def normalize_key(value) -> str:
    text = clean(value).upper()
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def required_indexes(header: list[str], columns: list[str], source_name: str) -> dict[str, int]:
    normalized = {normalize_header(col): idx for idx, col in enumerate(header)}
    indexes = {}
    missing = []
    for col in columns:
        idx = normalized.get(normalize_header(col))
        if idx is None:
            missing.append(col)
        else:
            indexes[col] = idx
    if missing:
        raise ValueError(f"Kolom wajib tidak ada di {source_name}: {missing}. Header tersedia: {header}")
    return indexes


def get_cell(row: tuple, idx: int) -> str:
    if idx >= len(row):
        return ""
    return clean(row[idx])


def parse_percent(value) -> float | None:
    text = clean(value)
    if not text:
        return None
    text = text.replace("%", "").replace(",", ".")
    text = re.sub(r"[^0-9.\-]", "", text)
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def normalize_company_id(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        text = f"{float(value):.3f}"
    else:
        text = clean(value)
    if not text:
        return ""
    text = text.replace(",", ".")
    match = re.match(r"^(\d+)(?:\.(\d+))?$", text)
    if not match:
        return text
    left = match.group(1).zfill(3)
    right = (match.group(2) or "000")[:3].ljust(3, "0")
    return f"{left}.{right}"


def format_ipo_date(value) -> str:
    text = clean(value)
    if not text:
        return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            pass
    return text


def format_generated_id(prefix: str, number: int, width: int = 9) -> str:
    return f"{prefix}{number:0{width}d}"


def build_idx_company_lookup(idx_master: Path) -> dict[str, str]:
    stock_to_company_id = {}
    workbook = load_workbook(idx_master, read_only=True, data_only=True)
    try:
        if IDX_BASE_SHEET not in workbook.sheetnames:
            return stock_to_company_id
        sheet = workbook[IDX_BASE_SHEET]
        rows = sheet.iter_rows(values_only=True)
        header = [clean(value) for value in next(rows)]
        indexes = required_indexes(header, ["Company ID", "Kode Emiten (Ticker)"], IDX_BASE_SHEET)
        for row in rows:
            company_id = normalize_company_id(row[indexes["Company ID"]] if indexes["Company ID"] < len(row) else "")
            stock_code = normalize_key(row[indexes["Kode Emiten (Ticker)"]] if indexes["Kode Emiten (Ticker)"] < len(row) else "")
            if company_id and stock_code and stock_code not in stock_to_company_id:
                stock_to_company_id[stock_code] = company_id
    finally:
        workbook.close()
    return stock_to_company_id


def build_shareholder_lookup(idx_master: Path) -> dict[str, dict[str, str]]:
    if not idx_master.exists():
        log(f"IDX master tidak ditemukan, shareholder columns akan kosong: {idx_master}")
        return {}

    log(f"Loading shareholder lookup: {idx_master}")
    shareholders: dict[str, dict[str, object]] = {}

    workbook = load_workbook(idx_master, read_only=True, data_only=True)
    try:
        if IDX_SHAREHOLDER_SHEET not in workbook.sheetnames:
            log(f"Sheet shareholder tidak ada: {IDX_SHAREHOLDER_SHEET}")
            return {}

        sheet = workbook[IDX_SHAREHOLDER_SHEET]
        rows = sheet.iter_rows(values_only=True)
        header = [clean(value) for value in next(rows)]
        indexes = required_indexes(header, ["Company ID", "Name", "Persentase Saham"], IDX_SHAREHOLDER_SHEET)

        for row in rows:
            company_id = normalize_company_id(row[indexes["Company ID"]] if indexes["Company ID"] < len(row) else "")
            if not company_id:
                continue
            name = get_cell(row, indexes["Name"])
            pct_raw = get_cell(row, indexes["Persentase Saham"])
            pct_num = parse_percent(pct_raw)
            item = shareholders.setdefault(
                company_id,
                {
                    "count": 0,
                    "top_name": "",
                    "top_percentage": "",
                    "top_percentage_num": None,
                },
            )
            if name:
                item["count"] = int(item["count"]) + 1
            if pct_num is not None and (
                item["top_percentage_num"] is None or pct_num > float(item["top_percentage_num"])
            ):
                item["top_name"] = name
                item["top_percentage"] = f"{pct_num:g}"
                item["top_percentage_num"] = pct_num
    finally:
        workbook.close()

    cleaned = {
        company_id: {
            "shareholder_count": str(item["count"]) if item["count"] else "",
            "top_shareholder_name": str(item["top_name"]),
            "top_shareholder_percentage": str(item["top_percentage"]),
        }
        for company_id, item in shareholders.items()
    }
    log(f"Shareholder lookup loaded: {len(cleaned):,} company IDs")
    return cleaned


def build_shareholder_detail_lookup(idx_master: Path) -> dict[str, list[dict[str, str]]]:
    if not idx_master.exists():
        log(f"IDX master tidak ditemukan, ownership profile akan header-only: {idx_master}")
        return {}

    log(f"Loading shareholder detail lookup: {idx_master}")
    shareholders: dict[str, list[dict[str, str]]] = {}

    workbook = load_workbook(idx_master, read_only=True, data_only=True)
    try:
        if IDX_SHAREHOLDER_SHEET not in workbook.sheetnames:
            log(f"Sheet shareholder tidak ada: {IDX_SHAREHOLDER_SHEET}")
            return {}

        sheet = workbook[IDX_SHAREHOLDER_SHEET]
        rows = sheet.iter_rows(values_only=True)
        header = [clean(value) for value in next(rows)]
        indexes = required_indexes(
            header,
            ["Company ID", "Name", "Tipe", "Jumlah Saham", "Persentase Saham"],
            IDX_SHAREHOLDER_SHEET,
        )

        for row in rows:
            company_id = normalize_company_id(row[indexes["Company ID"]] if indexes["Company ID"] < len(row) else "")
            if not company_id:
                continue

            pct_num = parse_percent(get_cell(row, indexes["Persentase Saham"]))
            shareholders.setdefault(company_id, []).append(
                {
                    "shareholder_type": get_cell(row, indexes["Tipe"]),
                    "stakeholder_name": get_cell(row, indexes["Name"]),
                    "ownership_amount": get_cell(row, indexes["Jumlah Saham"]),
                    "ownership_percentage": "" if pct_num is None else f"{pct_num:g}",
                    "designation": "",
                }
            )
    finally:
        workbook.close()

    log(f"Shareholder detail lookup loaded: {len(shareholders):,} company IDs")
    return shareholders


def iter_adhoc_rows(path: Path, sheet_name: str):
    log(f"Opening Adhoc workbook: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Sheet Adhoc '{sheet_name}' tidak ada. Sheet tersedia: {workbook.sheetnames}")
        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(values_only=True)
        header = [clean(value) for value in next(rows)]
        needed = [
            "CUST_NO",
            "Employer_Code",
            "MASTER_NM",
            "Company ID IDX",
            "Kode Emiten (Ticker)",
            "Tanggal IPO (Listed)",
            "Sektor",
            "Sub Sektor",
            "Industri",
            "Sub Industri",
            "Email",
            "Telepon",
            "Pair Category",
        ]
        indexes = required_indexes(header, needed, sheet_name)
        log(f"Adhoc header resolved from sheet '{sheet_name}'")
        for row in rows:
            yield {col: get_cell(row, idx) for col, idx in indexes.items()}
    finally:
        workbook.close()


def iter_parsed_rows(path: Path):
    log(f"Opening parsed address CSV: {path}")
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        needed = [
            "CUST_NO",
            "Employer_Code",
            "Alamat Lengkap",
            "RT",
            "RW",
            "Kodepos",
            "Kelurahan",
            "Kecamatan",
            "Kota/Kab",
            "Provinsi",
        ]
        missing = [col for col in needed if col not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"Kolom wajib tidak ada di parsed address CSV: {missing}. Header tersedia: {reader.fieldnames}")
        for row in reader:
            yield {key: clean(value) for key, value in row.items()}


def read_next(iterator):
    try:
        return next(iterator)
    except StopIteration:
        return None


def blank_parsed_address() -> dict[str, str]:
    return {
        "CUST_NO": "",
        "Employer_Code": "",
        "Alamat Lengkap": "",
        "RT": "",
        "RW": "",
        "Kodepos": "",
        "Kelurahan": "",
        "Kecamatan": "",
        "Kota/Kab": "",
        "Provinsi": "",
    }


def resolve_company_id(adhoc: dict[str, str], stock_lookup: dict[str, str]) -> str:
    company_id = normalize_company_id(adhoc["Company ID IDX"])
    if not company_id and adhoc["Kode Emiten (Ticker)"]:
        company_id = stock_lookup.get(normalize_key(adhoc["Kode Emiten (Ticker)"]), "")
    return company_id


def build_row(
    employer_id: str,
    adhoc: dict[str, str],
    parsed: dict[str, str],
    shareholder_lookup: dict[str, dict[str, str]],
    stock_lookup: dict[str, str],
    snapshot_date: str,
) -> dict[str, str]:
    pair_category = adhoc["Pair Category"].upper()
    employer_code = adhoc["Employer_Code"]
    stock_code = adhoc["Kode Emiten (Ticker)"]
    company_id = resolve_company_id(adhoc, stock_lookup)
    shareholder = shareholder_lookup.get(company_id, {})

    return {
        "employer_id": employer_id,
        "group_id": "",
        "nob_id": "",
        "cif": adhoc["CUST_NO"],
        "employer_name": adhoc["MASTER_NM"],
        "employer_code": employer_code,
        "stock_code": stock_code,
        "ipo_date": format_ipo_date(adhoc["Tanggal IPO (Listed)"]),
        "sector": adhoc["Sektor"],
        "sub_sector": adhoc["Sub Sektor"],
        "industry": adhoc["Industri"],
        "sub_industry": adhoc["Sub Industri"],
        "kbli": "",
        "is_top_1000": "1" if "IDX" in pair_category else "0",
        "is_pks": "1" if employer_code else "0",
        "tier": "",
        "group_name": "",
        "primary_email": adhoc["Email"],
        "primary_contact_no": adhoc["Telepon"],
        "cl_account": "",
        "cl_loan_type": "",
        "shareholder_count": shareholder.get("shareholder_count", ""),
        "top_shareholder_name": shareholder.get("top_shareholder_name", ""),
        "top_shareholder_percentage": shareholder.get("top_shareholder_percentage", ""),
        "account_count": "",
        "address_postcode": parsed["Kodepos"],
        "address_rt": parsed["RT"],
        "address_rw": parsed["RW"],
        "address_detail": parsed["Alamat Lengkap"],
        "address_village": parsed["Kelurahan"],
        "address_district": parsed["Kecamatan"],
        "address_city": parsed["Kota/Kab"],
        "address_province": parsed["Provinsi"],
        "is_primary_address": "1",
        "snapshot_date": snapshot_date,
    }


def build_employer_profile(args) -> Counter:
    adhoc_path = Path(args.adhoc_input)
    parsed_path = Path(args.parsed_address)
    output_path = Path(args.output)
    ownership_output_path = Path(args.ownership_output)
    temp_path = output_path.with_suffix(output_path.suffix + ".tmp")
    ownership_temp_path = ownership_output_path.with_suffix(ownership_output_path.suffix + ".tmp")
    snapshot_date = args.snapshot_date or date.today().isoformat()

    if output_path.exists() and not args.overwrite:
        raise FileExistsError(f"Output sudah ada: {output_path}. Pakai --overwrite kalau ingin ganti.")
    if ownership_output_path.exists() and not args.overwrite:
        raise FileExistsError(f"Output ownership sudah ada: {ownership_output_path}. Pakai --overwrite kalau ingin ganti.")

    shareholder_lookup = {} if args.no_shareholder else build_shareholder_lookup(Path(args.idx_master))
    shareholder_detail_lookup = {} if args.no_shareholder else build_shareholder_detail_lookup(Path(args.idx_master))
    stock_lookup = {} if args.no_shareholder else build_idx_company_lookup(Path(args.idx_master))

    stats = Counter()
    adhoc_iter = iter_adhoc_rows(adhoc_path, args.adhoc_sheet)
    parsed_iter = iter_parsed_rows(parsed_path)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    ownership_output_path.parent.mkdir(parents=True, exist_ok=True)
    if temp_path.exists():
        temp_path.unlink()
    if ownership_temp_path.exists():
        ownership_temp_path.unlink()

    try:
        with temp_path.open("w", encoding="utf-8-sig", newline="") as handle, ownership_temp_path.open(
            "w",
            encoding="utf-8-sig",
            newline="",
        ) as ownership_handle:
            writer = csv.DictWriter(handle, fieldnames=OUTPUT_COLUMNS)
            ownership_writer = csv.DictWriter(ownership_handle, fieldnames=OWNERSHIP_COLUMNS)
            writer.writeheader()
            ownership_writer.writeheader()

            while True:
                if args.limit is not None and stats["written_rows"] >= args.limit:
                    break

                adhoc = read_next(adhoc_iter)
                parsed = read_next(parsed_iter)

                if adhoc is None and parsed is None:
                    break
                if adhoc is None and parsed is not None:
                    if args.allow_partial or args.limit is not None:
                        break
                    raise RuntimeError("Parsed address CSV punya row lebih banyak dari Adhoc. Cek apakah sumbernya sama.")
                if parsed is None and adhoc is not None:
                    if args.allow_partial:
                        parsed = blank_parsed_address()
                        stats["blank_address_rows"] += 1
                    elif args.limit is not None:
                        log("Parsed address CSV habis lebih dulu. Stop karena --limit aktif.")
                        break
                    else:
                        raise RuntimeError(
                            "Parsed address CSV belum lengkap dibanding Adhoc. "
                            "Tunggu parse_adhoc_addresses_to_csv.py selesai, atau pakai --allow-partial "
                            "untuk full Adhoc rows dengan address kosong pada row yang belum ter-parse."
                        )

                stats["read_rows"] += 1
                if parsed["CUST_NO"] and adhoc["CUST_NO"] != parsed["CUST_NO"]:
                    stats["cust_no_mismatch"] += 1
                    if not args.allow_key_mismatch:
                        raise RuntimeError(
                            f"CUST_NO mismatch di row data ke-{stats['read_rows']:,}: "
                            f"Adhoc={adhoc['CUST_NO']} Parsed={parsed['CUST_NO']}"
                        )

                employer_id = format_generated_id("EMP", stats["written_rows"] + 1)
                out_row = build_row(employer_id, adhoc, parsed, shareholder_lookup, stock_lookup, snapshot_date)
                writer.writerow(out_row)
                stats["written_rows"] += 1
                if out_row["is_top_1000"] == "1":
                    stats["is_top_1000_rows"] += 1
                if out_row["is_pks"] == "1":
                    stats["is_pks_rows"] += 1
                if out_row["shareholder_count"]:
                    stats["shareholder_rows_filled"] += 1

                if not args.no_shareholder:
                    company_id = resolve_company_id(adhoc, stock_lookup)
                    shareholder_rows = shareholder_detail_lookup.get(company_id, [])
                    for shareholder in shareholder_rows:
                        stats["ownership_written_rows"] += 1
                        ownership_writer.writerow(
                            {
                                "stakeholder_id": format_generated_id(
                                    "STK",
                                    stats["ownership_written_rows"],
                                    width=12,
                                ),
                                "employer_id": employer_id,
                                "employer_name": adhoc["MASTER_NM"],
                                "stock_code": adhoc["Kode Emiten (Ticker)"],
                                "group_name": "",
                                "sector": adhoc["Sektor"],
                                "shareholder_type": shareholder["shareholder_type"],
                                "stakeholder_name": shareholder["stakeholder_name"],
                                "ownership_amount": shareholder["ownership_amount"],
                                "ownership_percentage": shareholder["ownership_percentage"],
                                "designation": shareholder["designation"],
                                "snapshot_date": snapshot_date,
                            }
                        )

                if args.progress_every and stats["written_rows"] % args.progress_every == 0:
                    log(
                        f"Written profile rows: {stats['written_rows']:,} | "
                        f"ownership rows: {stats['ownership_written_rows']:,}"
                    )

        temp_path.replace(output_path)
        ownership_temp_path.replace(ownership_output_path)
    except Exception:
        if temp_path.exists():
            temp_path.unlink()
        if ownership_temp_path.exists():
            ownership_temp_path.unlink()
        raise

    return stats


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Build employer_profile CSV from Adhoc workbook and parsed address CSV.")
    parser.add_argument("--adhoc-input", default=str(DEFAULT_ADHOC_INPUT), help="Adhoc source workbook path.")
    parser.add_argument("--adhoc-sheet", default=ADHOC_SHEET, help="Adhoc source sheet name.")
    parser.add_argument("--parsed-address", default=str(DEFAULT_PARSED_ADDRESS), help="Parsed address CSV path.")
    parser.add_argument("--idx-master", default=str(DEFAULT_IDX_MASTER), help="Master LOV IDX workbook path for shareholder lookup.")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="Output employer_profile CSV path.")
    parser.add_argument("--ownership-output", default=str(DEFAULT_OWNERSHIP_OUTPUT), help="Output employer_ownership_profile CSV path.")
    parser.add_argument("--snapshot-date", default=None, help="Snapshot date. Default: today.")
    parser.add_argument("--limit", type=int, default=None, help="Limit rows for sample/testing.")
    parser.add_argument("--progress-every", type=int, default=50_000, help="Print progress per N rows.")
    parser.add_argument("--allow-partial", action="store_true", help="Allow output when parsed address has fewer rows than Adhoc.")
    parser.add_argument("--allow-key-mismatch", action="store_true", help="Allow row-by-row CUST_NO mismatch.")
    parser.add_argument("--no-shareholder", action="store_true", help="Leave shareholder fields blank.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output if exists.")
    parser.add_argument("--log", default=str(DEFAULT_LOG), help="Log file path. Use --log \"\" to disable file log.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    setup_logging(args.log or None)

    log(f"Adhoc input: {args.adhoc_input}")
    log(f"Parsed address: {args.parsed_address}")
    log(f"IDX master: {args.idx_master}")
    log(f"Output: {args.output}")
    log(f"Ownership output: {args.ownership_output}")
    log(f"Snapshot date: {args.snapshot_date or date.today().isoformat()}")

    stats = build_employer_profile(args)
    log("Done.")
    for key, value in stats.items():
        log(f"{key}: {value:,}")
    log(f"Saved CSV: {args.output}")
    log(f"Saved ownership CSV: {args.ownership_output}")


if __name__ == "__main__":
    main()
