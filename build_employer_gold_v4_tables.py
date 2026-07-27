from __future__ import annotations

import argparse
import csv
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from build_employer_profile_csv import (
    ADHOC_SHEET,
    DEFAULT_ADHOC_INPUT,
    DEFAULT_IDX_MASTER,
    DEFAULT_PARSED_ADDRESS,
    blank_parsed_address,
    build_idx_company_lookup,
    build_shareholder_detail_lookup,
    clean,
    format_generated_id,
    iter_adhoc_rows,
    iter_parsed_rows,
    read_next,
    resolve_company_id,
    setup_logging,
    log,
)


BASE_DIR = Path(__file__).resolve().parent

DEFAULT_EMPLOYER_OUTPUT = BASE_DIR / "employer_gold_v4_employer.csv"
DEFAULT_ACCOUNT_OUTPUT = BASE_DIR / "employer_gold_v4_employer_account.csv"
DEFAULT_ADDRESS_OUTPUT = BASE_DIR / "employer_gold_v4_address.csv"
DEFAULT_STAKEHOLDER_OUTPUT = BASE_DIR / "employer_gold_v4_employer_stakeholder.csv"
DEFAULT_LOG = BASE_DIR / "build_employer_gold_v4_tables.log"

EMPLOYER_COLUMNS = [
    "employer_id",
    "group_id",
    "nob_id",
    "cif",
    "employer_code",
    "employer_name",
    "primary_telephone",
    "primary_email",
    "industry",
    "tiering",
    "is_pks",
    "is_ntb",
]

ACCOUNT_COLUMNS = [
    "account_id",
    "cif",
    "branch_code",
    "account_number",
    "currency",
    "product_code",
    "account_type",
    "is_sharia",
]

ADDRESS_COLUMNS = [
    "address_id",
    "postcode_id",
    "cif",
    "is_primary",
    "rt",
    "rw",
    "address_detail",
    "subdistrict",
    "district",
    "city",
    "province",
]

STAKEHOLDER_COLUMNS = [
    "stakeholder_id",
    "employer_id",
    "stakeholder_name",
    "shareholder_type",
    "ownership_amount",
    "ownership_percentage",
    "designation",
    "effective_date",
    "expiry_date",
    "is_current",
    "create_by",
    "update_by",
]


def open_output(path: Path, columns: list[str], overwrite: bool):
    if path.exists() and not overwrite:
        raise FileExistsError(f"Output sudah ada: {path}. Pakai --overwrite kalau ingin ganti.")
    temp_path = path.with_suffix(path.suffix + ".tmp")
    if temp_path.exists():
        temp_path.unlink()
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = temp_path.open("w", encoding="utf-8-sig", newline="")
    writer = csv.DictWriter(handle, fieldnames=columns)
    writer.writeheader()
    return handle, writer, temp_path


def replace_outputs(temp_paths: list[tuple[Path, Path]]) -> None:
    for temp_path, final_path in temp_paths:
        temp_path.replace(final_path)


def cleanup_outputs(temp_paths: list[Path]) -> None:
    for temp_path in temp_paths:
        if temp_path.exists():
            temp_path.unlink()


def build_tables(args) -> Counter:
    snapshot_date = args.snapshot_date or date.today().isoformat()
    stock_lookup = build_idx_company_lookup(Path(args.idx_master))
    shareholder_lookup = build_shareholder_detail_lookup(Path(args.idx_master))

    adhoc_iter = iter_adhoc_rows(Path(args.adhoc_input), args.adhoc_sheet)
    parsed_iter = iter_parsed_rows(Path(args.parsed_address))
    stats = Counter()

    outputs = [
        (Path(args.employer_output), EMPLOYER_COLUMNS),
        (Path(args.account_output), ACCOUNT_COLUMNS),
        (Path(args.address_output), ADDRESS_COLUMNS),
        (Path(args.stakeholder_output), STAKEHOLDER_COLUMNS),
    ]

    handles = []
    temp_pairs: list[tuple[Path, Path]] = []
    temp_paths: list[Path] = []

    try:
        opened = [open_output(path, columns, args.overwrite) for path, columns in outputs]
        handles = [item[0] for item in opened]
        employer_writer, account_writer, address_writer, stakeholder_writer = [item[1] for item in opened]
        temp_pairs = [(item[2], outputs[idx][0]) for idx, item in enumerate(opened)]
        temp_paths = [item[2] for item in opened]

        while True:
            if args.limit is not None and stats["employer_rows"] >= args.limit:
                break

            adhoc = read_next(adhoc_iter)
            parsed = read_next(parsed_iter)

            if adhoc is None and parsed is None:
                break
            if adhoc is None and parsed is not None:
                if args.allow_partial or args.limit is not None:
                    break
                raise RuntimeError("Parsed address CSV punya row lebih banyak dari Adhoc. Cek sumber input.")
            if parsed is None and adhoc is not None:
                if args.allow_partial:
                    parsed = blank_parsed_address()
                    stats["blank_address_rows"] += 1
                elif args.limit is not None:
                    break
                else:
                    raise RuntimeError(
                        "Parsed address CSV belum lengkap dibanding Adhoc. "
                        "Pakai --allow-partial untuk tetap full row dengan address kosong."
                    )

            if parsed["CUST_NO"] and adhoc["CUST_NO"] != parsed["CUST_NO"]:
                stats["cust_no_mismatch"] += 1
                if not args.allow_key_mismatch:
                    raise RuntimeError(
                        f"CUST_NO mismatch di row ke-{stats['employer_rows'] + 1:,}: "
                        f"Adhoc={adhoc['CUST_NO']} Parsed={parsed['CUST_NO']}"
                    )

            row_number = stats["employer_rows"] + 1
            employer_id = format_generated_id("EMP", row_number)
            account_id = format_generated_id("ACC", row_number)
            address_id = format_generated_id("ADR", row_number)
            employer_code = adhoc["Employer_Code"]
            pair_category = adhoc["Pair Category"].upper()

            employer_writer.writerow(
                {
                    "employer_id": employer_id,
                    "group_id": "",
                    "nob_id": "",
                    "cif": adhoc["CUST_NO"],
                    "employer_code": employer_code,
                    "employer_name": adhoc["MASTER_NM"],
                    "primary_telephone": adhoc["Telepon"],
                    "primary_email": adhoc["Email"],
                    "industry": adhoc["Industri"],
                    "tiering": "",
                    "is_pks": "1" if employer_code else "0",
                    "is_ntb": "1" if "IDX" in pair_category else "0",
                }
            )
            stats["employer_rows"] += 1

            account_writer.writerow(
                {
                    "account_id": account_id,
                    "cif": adhoc["CUST_NO"],
                    "branch_code": "",
                    "account_number": "",
                    "currency": "",
                    "product_code": "",
                    "account_type": "",
                    "is_sharia": "",
                }
            )
            stats["account_rows"] += 1

            address_writer.writerow(
                {
                    "address_id": address_id,
                    "postcode_id": parsed["Kodepos"],
                    "cif": adhoc["CUST_NO"],
                    "is_primary": "1",
                    "rt": parsed["RT"],
                    "rw": parsed["RW"],
                    "address_detail": parsed["Alamat Lengkap"],
                    "subdistrict": parsed["Kelurahan"],
                    "district": parsed["Kecamatan"],
                    "city": parsed["Kota/Kab"],
                    "province": parsed["Provinsi"],
                }
            )
            stats["address_rows"] += 1

            company_id = resolve_company_id(adhoc, stock_lookup)
            for shareholder in shareholder_lookup.get(company_id, []):
                stats["stakeholder_rows"] += 1
                stakeholder_writer.writerow(
                    {
                        "stakeholder_id": format_generated_id("STK", stats["stakeholder_rows"], width=12),
                        "employer_id": employer_id,
                        "stakeholder_name": shareholder["stakeholder_name"],
                        "shareholder_type": shareholder["shareholder_type"],
                        "ownership_amount": shareholder["ownership_amount"],
                        "ownership_percentage": shareholder["ownership_percentage"],
                        "designation": shareholder["designation"],
                        "effective_date": "",
                        "expiry_date": "",
                        "is_current": "1",
                        "create_by": "",
                        "update_by": "",
                    }
                )

            if args.progress_every and stats["employer_rows"] % args.progress_every == 0:
                log(
                    f"Rows employer/account/address: {stats['employer_rows']:,} | "
                    f"stakeholder: {stats['stakeholder_rows']:,}"
                )

        for handle in handles:
            handle.close()
        handles = []
        replace_outputs(temp_pairs)
    except Exception:
        for handle in handles:
            handle.close()
        cleanup_outputs(temp_paths)
        raise

    stats["snapshot_date"] = snapshot_date
    return stats


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Build Employer Gold v4 CSV tables.")
    parser.add_argument("--adhoc-input", default=str(DEFAULT_ADHOC_INPUT), help="Adhoc source workbook path.")
    parser.add_argument("--adhoc-sheet", default=ADHOC_SHEET, help="Adhoc source sheet.")
    parser.add_argument("--parsed-address", default=str(DEFAULT_PARSED_ADDRESS), help="Parsed address CSV path.")
    parser.add_argument("--idx-master", default=str(DEFAULT_IDX_MASTER), help="Master LOV IDX workbook path.")
    parser.add_argument("--employer-output", default=str(DEFAULT_EMPLOYER_OUTPUT), help="Output EMPLOYER CSV.")
    parser.add_argument("--account-output", default=str(DEFAULT_ACCOUNT_OUTPUT), help="Output EMPLOYER_ACCOUNT CSV.")
    parser.add_argument("--address-output", default=str(DEFAULT_ADDRESS_OUTPUT), help="Output ADDRESS CSV.")
    parser.add_argument("--stakeholder-output", default=str(DEFAULT_STAKEHOLDER_OUTPUT), help="Output EMPLOYER_STAKEHOLDER CSV.")
    parser.add_argument("--snapshot-date", default=None, help="Snapshot date. Default: today.")
    parser.add_argument("--limit", type=int, default=None, help="Limit rows for sample/testing.")
    parser.add_argument("--progress-every", type=int, default=50_000, help="Print progress per N rows.")
    parser.add_argument("--allow-partial", action="store_true", default=True, help="Full Adhoc rows, blank address when parsed CSV ends.")
    parser.add_argument("--strict-address", action="store_true", help="Require parsed address CSV to have all Adhoc rows.")
    parser.add_argument("--allow-key-mismatch", action="store_true", help="Allow row-by-row CUST_NO mismatch.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output files.")
    parser.add_argument("--log", default=str(DEFAULT_LOG), help="Log path. Use --log \"\" to disable file log.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    if args.strict_address:
        args.allow_partial = False

    setup_logging(args.log or None)
    log(f"Adhoc input: {args.adhoc_input}")
    log(f"Parsed address: {args.parsed_address}")
    log(f"IDX master: {args.idx_master}")
    log(f"Employer output: {args.employer_output}")
    log(f"Account output: {args.account_output}")
    log(f"Address output: {args.address_output}")
    log(f"Stakeholder output: {args.stakeholder_output}")

    stats = build_tables(args)
    log("Done.")
    for key, value in stats.items():
        if isinstance(value, int):
            log(f"{key}: {value:,}")
        else:
            log(f"{key}: {value}")


if __name__ == "__main__":
    main()
