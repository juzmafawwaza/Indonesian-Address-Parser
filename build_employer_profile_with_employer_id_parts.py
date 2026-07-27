from __future__ import annotations

import argparse
import csv
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from build_employer_profile_csv import (
    DEFAULT_ADHOC_INPUT,
    DEFAULT_IDX_MASTER,
    DEFAULT_PARSED_ADDRESS,
    OUTPUT_COLUMNS,
    ADHOC_SHEET,
    build_idx_company_lookup,
    build_row,
    build_shareholder_lookup,
    clean,
    format_generated_id,
    iter_adhoc_rows,
    iter_parsed_rows,
    read_next,
    setup_logging,
    log,
)


BASE_DIR = Path(__file__).resolve().parent

DEFAULT_PART1_OUTPUT = BASE_DIR / "employer_profile_with_employer_id_part1.csv"
DEFAULT_PART2_OUTPUT = BASE_DIR / "employer_profile_with_employer_id_part2.csv"
DEFAULT_LOG = BASE_DIR / "build_employer_profile_with_employer_id_parts.log"


def count_csv_data_rows(path: Path) -> int:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        next(reader)
        return sum(1 for _ in reader)


def open_part(path: Path, overwrite: bool):
    if path.exists() and not overwrite:
        raise FileExistsError(f"Output sudah ada: {path}. Pakai --overwrite kalau ingin ganti.")
    temp_path = path.with_suffix(path.suffix + ".tmp")
    if temp_path.exists():
        temp_path.unlink()
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = temp_path.open("w", encoding="utf-8-sig", newline="")
    writer = csv.DictWriter(handle, fieldnames=OUTPUT_COLUMNS)
    writer.writeheader()
    return handle, writer, temp_path


def build_parts(args) -> Counter:
    adhoc_path = Path(args.adhoc_input)
    parsed_path = Path(args.parsed_address)
    part1_path = Path(args.part1_output)
    part2_path = Path(args.part2_output)
    snapshot_date = args.snapshot_date or date.today().isoformat()

    total_rows = count_csv_data_rows(parsed_path)
    split_at = args.split_at or ((total_rows + 1) // 2)
    log(f"Parsed address rows: {total_rows:,}")
    log(f"Split at row: {split_at:,}")

    shareholder_lookup = {} if args.no_shareholder else build_shareholder_lookup(Path(args.idx_master))
    stock_lookup = {} if args.no_shareholder else build_idx_company_lookup(Path(args.idx_master))

    part1_handle = None
    part2_handle = None
    temp_paths = []
    stats = Counter()

    try:
        part1_handle, part1_writer, part1_temp = open_part(part1_path, args.overwrite)
        part2_handle, part2_writer, part2_temp = open_part(part2_path, args.overwrite)
        temp_paths = [part1_temp, part2_temp]

        adhoc_iter = iter_adhoc_rows(adhoc_path, args.adhoc_sheet)
        parsed_iter = iter_parsed_rows(parsed_path)

        while True:
            adhoc = read_next(adhoc_iter)
            parsed = read_next(parsed_iter)

            if adhoc is None and parsed is None:
                break
            if adhoc is None and parsed is not None:
                raise RuntimeError("Parsed address CSV punya row lebih banyak dari Adhoc. Cek sumber input.")
            if parsed is None and adhoc is not None:
                raise RuntimeError("Parsed address CSV lebih sedikit dari Adhoc. Tunggu parsing address selesai.")

            row_number = stats["total_rows"] + 1
            if parsed["CUST_NO"] and adhoc["CUST_NO"] != parsed["CUST_NO"]:
                raise RuntimeError(
                    f"CUST_NO mismatch di row ke-{row_number:,}: "
                    f"Adhoc={adhoc['CUST_NO']} Parsed={parsed['CUST_NO']}"
                )

            employer_id = format_generated_id("EMP", row_number)
            out_row = build_row(employer_id, adhoc, parsed, shareholder_lookup, stock_lookup, snapshot_date)
            if row_number <= split_at:
                part1_writer.writerow(out_row)
                stats["part1_rows"] += 1
            else:
                part2_writer.writerow(out_row)
                stats["part2_rows"] += 1

            stats["total_rows"] += 1
            if out_row["address_detail"] or out_row["address_postcode"] or out_row["address_city"]:
                stats["rows_with_address"] += 1
            if out_row["shareholder_count"]:
                stats["shareholder_rows_filled"] += 1

            if args.progress_every and stats["total_rows"] % args.progress_every == 0:
                log(
                    f"Written rows: {stats['total_rows']:,} | "
                    f"part1: {stats['part1_rows']:,} | part2: {stats['part2_rows']:,}"
                )

        part1_handle.close()
        part2_handle.close()
        part1_handle = None
        part2_handle = None
        part1_temp.replace(part1_path)
        part2_temp.replace(part2_path)
    except Exception:
        if part1_handle is not None:
            part1_handle.close()
        if part2_handle is not None:
            part2_handle.close()
        for temp_path in temp_paths:
            if temp_path.exists():
                temp_path.unlink()
        raise

    return stats


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Build split employer_profile_with_employer_id CSV parts from completed parsed address.")
    parser.add_argument("--adhoc-input", default=str(DEFAULT_ADHOC_INPUT), help="Adhoc source workbook path.")
    parser.add_argument("--adhoc-sheet", default=ADHOC_SHEET, help="Adhoc source sheet name.")
    parser.add_argument("--parsed-address", default=str(DEFAULT_PARSED_ADDRESS), help="Completed parsed address CSV path.")
    parser.add_argument("--idx-master", default=str(DEFAULT_IDX_MASTER), help="Master LOV IDX workbook path.")
    parser.add_argument("--part1-output", default=str(DEFAULT_PART1_OUTPUT), help="Output part 1 CSV path.")
    parser.add_argument("--part2-output", default=str(DEFAULT_PART2_OUTPUT), help="Output part 2 CSV path.")
    parser.add_argument("--snapshot-date", default=None, help="Snapshot date. Default: today.")
    parser.add_argument("--split-at", type=int, default=None, help="Last data row written to part 1. Default: half of parsed rows.")
    parser.add_argument("--progress-every", type=int, default=50_000, help="Print progress per N rows.")
    parser.add_argument("--no-shareholder", action="store_true", help="Leave shareholder summary fields blank.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output files.")
    parser.add_argument("--log", default=str(DEFAULT_LOG), help="Log file path. Use --log \"\" to disable file log.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    setup_logging(args.log or None)
    log(f"Adhoc input: {args.adhoc_input}")
    log(f"Parsed address: {args.parsed_address}")
    log(f"Part 1 output: {args.part1_output}")
    log(f"Part 2 output: {args.part2_output}")
    log(f"Snapshot date: {args.snapshot_date or date.today().isoformat()}")

    stats = build_parts(args)
    log("Done.")
    for key, value in stats.items():
        log(f"{key}: {value:,}")


if __name__ == "__main__":
    main()
