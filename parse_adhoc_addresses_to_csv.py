from __future__ import annotations

import argparse
import csv
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from address_ner_pipeline import PostcodeResolver, load_street_resolver, process_dataframe


BASE_DIR = Path(__file__).resolve().parent

DEFAULT_INPUT = BASE_DIR / "Adhoc_Master_Mapping_v2_append_unmatched_master_FULL_with_ahu_city_province.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "adhoc_address_parsed_output.csv"
DEFAULT_POSTCODE_MASTER = BASE_DIR / "Golden Data Postcode v2.xlsx"
DEFAULT_STREET_INDEX = BASE_DIR / "golden_location_candidates_from_osm.csv"
DEFAULT_LOG = BASE_DIR / "parse_adhoc_addresses_to_csv.log"

SOURCE_COLUMNS = [
    "CUST_NO",
    "Employer_Code",
    "Master Employer Name",
    "Alamat Lengkap",
]

INPUT_COLUMN_ALIASES = {
    "CUST_NO": ["CUST_NO"],
    "Employer_Code": ["Employer_Code", "Employer Code"],
    "Master Employer Name": ["MASTER_NM"],
    "Alamat Lengkap": ["Alamat Lengkap"],
}

PARSED_COLUMNS = [
    "Address Normalize",
    "Jalan",
    "RT",
    "RW",
    "Kodepos",
    "Kode Kemendagri",
    "Kode DATI II",
    "Kelurahan",
    "Kecamatan",
    "Kota/Kab",
    "Provinsi",
]

OUTPUT_COLUMNS = SOURCE_COLUMNS + PARSED_COLUMNS

LOG_PATH: Path | None = None


def setup_logging(path: str | None, append: bool = False) -> None:
    global LOG_PATH
    LOG_PATH = Path(path) if path else None
    if LOG_PATH is None:
        return
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    mode = "a" if append else "w"
    with LOG_PATH.open(mode, encoding="utf-8") as handle:
        handle.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] Log started\n")


def log(message: str) -> None:
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    print(line, flush=True)
    if LOG_PATH is None:
        return
    with LOG_PATH.open("a", encoding="utf-8") as handle:
        handle.write(line + "\n")


def clean_cell(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def count_existing_output_rows(path: Path) -> int:
    if not path.exists():
        return 0
    with path.open("r", encoding="utf-8-sig", newline="", errors="ignore") as handle:
        row_count = sum(1 for _row in csv.reader(handle))
    return max(0, row_count - 1)


def validate_output_path(path: Path, overwrite: bool, resume: bool) -> None:
    if path.exists() and not overwrite and not resume:
        raise FileExistsError(
            f"Output sudah ada: {path}. Pakai --overwrite untuk ganti, atau --resume untuk lanjut append."
        )
    if path.exists() and overwrite:
        path.unlink()
    path.parent.mkdir(parents=True, exist_ok=True)


def first_non_empty(values) -> str:
    for value in values:
        cleaned = clean_cell(value)
        if cleaned:
            return cleaned
    return ""


def resolve_input_columns(available_columns: list[str]) -> dict[str, list[str]]:
    normalized_columns = {}
    for column in available_columns:
        key = normalize_header(column)
        if key:
            normalized_columns.setdefault(key, column)

    resolved = {}
    for output_col in SOURCE_COLUMNS:
        matches = [
            normalized_columns[normalize_header(candidate)]
            for candidate in INPUT_COLUMN_ALIASES[output_col]
            if normalize_header(candidate) in normalized_columns
        ]
        if not matches:
            raise ValueError(
                f"Kolom Adhoc belum lengkap: '{output_col}'. "
                f"Alias yang dicari: {INPUT_COLUMN_ALIASES[output_col]}. "
                f"Kolom tersedia: {available_columns}"
            )
        resolved[output_col] = matches
    return resolved


def normalize_header(value) -> str:
    return clean_cell(value).casefold()


def write_chunk(records: list[dict], output: Path, resolver: PostcodeResolver, street_resolver, chunk_label: str = "") -> int:
    if not records:
        return 0

    label = f" {chunk_label}" if chunk_label else ""
    log(f"Start parsing chunk{label}: {len(records):,} rows")
    source_df = pd.DataFrame(records, columns=SOURCE_COLUMNS).fillna("").astype(str)
    parsed_df = process_dataframe(
        source_df,
        "Alamat Lengkap",
        resolver,
        street_resolver=street_resolver,
    )
    out = pd.concat(
        [
            source_df[SOURCE_COLUMNS].reset_index(drop=True),
            parsed_df[PARSED_COLUMNS].reset_index(drop=True),
        ],
        axis=1,
    )

    is_new_file = not output.exists() or output.stat().st_size == 0
    out.to_csv(
        output,
        mode="a",
        header=is_new_file,
        index=False,
        encoding="utf-8-sig" if is_new_file else "utf-8",
        columns=OUTPUT_COLUMNS,
    )
    log(f"Finished writing chunk{label}: {len(out):,} rows")
    return len(out)


def iter_excel_rows(path: Path, sheet_name: str):
    log(f"Opening Excel workbook: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        log(f"Excel workbook opened. Sheets: {', '.join(workbook.sheetnames)}")
        if sheet_name not in workbook.sheetnames:
            available = ", ".join(workbook.sheetnames)
            raise ValueError(f"Sheet '{sheet_name}' tidak ada. Sheet tersedia: {available}")

        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(values_only=True)
        try:
            header = [clean_cell(value) for value in next(rows)]
        except StopIteration:
            return

        input_columns = resolve_input_columns(header)
        indexes = {out_col: [header.index(in_col) for in_col in in_cols] for out_col, in_cols in input_columns.items()}
        log(f"Header resolved from sheet '{sheet_name}': {input_columns}")
        log("Start streaming Excel rows...")
        for row in rows:
            yield {
                col: first_non_empty(row[idx] if idx < len(row) else "" for idx in indexes[col])
                for col in SOURCE_COLUMNS
            }
    finally:
        workbook.close()


def parse_excel(args, resolver: PostcodeResolver, street_resolver) -> int:
    output = Path(args.output)
    skip_rows = count_existing_output_rows(output) if args.resume else 0
    if skip_rows:
        log(f"Resume aktif. Skip source rows yang sudah ada di output: {skip_rows}")

    processed = 0
    seen = 0
    chunk = []

    for record in iter_excel_rows(Path(args.input), args.sheet):
        if seen < skip_rows:
            seen += 1
            continue
        if args.limit is not None and processed + len(chunk) >= args.limit:
            break

        chunk.append(record)
        seen += 1

        if len(chunk) >= args.chunk_size:
            chunk_start = seen - len(chunk) + 1
            log(f"Collected chunk source rows {chunk_start:,}-{seen:,}")
            written = write_chunk(chunk, output, resolver, street_resolver, chunk_label=f"{chunk_start:,}-{seen:,}")
            processed += written
            log(f"Processed new rows: {processed:,}")
            chunk = []

    if chunk and (args.limit is None or processed < args.limit):
        if args.limit is not None:
            chunk = chunk[: args.limit - processed]
        chunk_start = seen - len(chunk) + 1
        log(f"Collected final chunk source rows {chunk_start:,}-{seen:,}")
        written = write_chunk(chunk, output, resolver, street_resolver, chunk_label=f"{chunk_start:,}-{seen:,}")
        processed += written
        log(f"Processed new rows: {processed:,}")

    return processed


def parse_csv(args, resolver: PostcodeResolver, street_resolver) -> int:
    output = Path(args.output)
    skip_rows = count_existing_output_rows(output) if args.resume else 0
    processed = 0

    for chunk in pd.read_csv(Path(args.input), dtype=str, chunksize=args.chunk_size):
        chunk = chunk.fillna("")
        input_columns = resolve_input_columns(list(chunk.columns))

        if skip_rows:
            if len(chunk) <= skip_rows:
                skip_rows -= len(chunk)
                continue
            chunk = chunk.iloc[skip_rows:].copy()
            skip_rows = 0

        if args.limit is not None:
            remaining = args.limit - processed
            if remaining <= 0:
                break
            chunk = chunk.head(remaining).copy()

        records = []
        for _, row in chunk.iterrows():
            records.append(
                {
                    output_col: first_non_empty(row.get(input_col, "") for input_col in input_columns[output_col])
                    for output_col in SOURCE_COLUMNS
                }
            )
        written = write_chunk(records, output, resolver, street_resolver)
        processed += written
        log(f"Processed new rows: {processed:,}")

    return processed


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Parse Adhoc Excel addresses and export selected identity + parsing columns to CSV.")
    parser.add_argument("--input", default=str(DEFAULT_INPUT), help="Adhoc input .xlsx/.csv path.")
    parser.add_argument("--sheet", default="Adhoc Mapping", help="Excel sheet name. Ignored for CSV.")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="Output CSV path.")
    parser.add_argument("--postcode-master", default=str(DEFAULT_POSTCODE_MASTER), help="Golden postcode .xlsx/.csv path.")
    parser.add_argument("--postcode-sheet", default="Kode Pos", help="Golden postcode workbook sheet name.")
    parser.add_argument("--street-index", default=str(DEFAULT_STREET_INDEX), help="Golden location candidate CSV path.")
    parser.add_argument("--chunk-size", type=int, default=500, help="Rows processed per chunk.")
    parser.add_argument("--limit", type=int, default=None, help="Optional max new rows for testing.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output if it already exists.")
    parser.add_argument("--resume", action="store_true", help="Append and skip rows already written to output.")
    parser.add_argument("--no-street-index", action="store_true", help="Disable Golden Jalan/Location lookup.")
    parser.add_argument("--log", default=str(DEFAULT_LOG), help="Progress log path. Use --log \"\" to disable file log.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    input_path = Path(args.input)
    output_path = Path(args.output)

    if args.overwrite and args.resume:
        raise ValueError("Pilih salah satu: --overwrite atau --resume, jangan keduanya.")

    setup_logging(args.log or None, append=args.resume)
    validate_output_path(output_path, overwrite=args.overwrite, resume=args.resume)

    log(f"Input: {input_path}")
    log(f"Output: {output_path}")
    log(f"Chunk size: {args.chunk_size:,}")
    if LOG_PATH is not None:
        log(f"Log: {LOG_PATH}")

    log(f"Loading postcode master: {args.postcode_master}")
    resolver = PostcodeResolver(args.postcode_master, sheet_name=args.postcode_sheet)
    log("Postcode master loaded.")
    log(f"Loading street/location index: {args.street_index}")
    street_resolver = None if args.no_street_index else load_street_resolver(args.street_index)
    if street_resolver is None:
        log("Street/location index: disabled or not found.")
    else:
        log(f"Street/location index loaded: {args.street_index}")

    suffix = input_path.suffix.lower()
    if suffix == ".csv":
        processed = parse_csv(args, resolver, street_resolver)
    elif suffix in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        processed = parse_excel(args, resolver, street_resolver)
    else:
        raise ValueError("Input harus .xlsx/.xlsm atau .csv")

    log(f"Done. New rows processed: {processed:,}")
    log(f"Saved CSV: {output_path}")


if __name__ == "__main__":
    main()
