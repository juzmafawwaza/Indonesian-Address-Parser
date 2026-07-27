from __future__ import annotations

import argparse
import re
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook


BASE_DIR = Path(__file__).resolve().parent

DEFAULT_ADHOC_INPUT = BASE_DIR / "Adhoc_Master_Mapping_v2_append_unmatched_master_FULL.xlsx"
DEFAULT_AHU_SOURCE = BASE_DIR / "Company Name 1 June 2026.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "Adhoc_Master_Mapping_v2_append_unmatched_master_FULL_with_ahu_city_province.xlsx"

DEFAULT_ADHOC_SHEET = "Adhoc Mapping"
DEFAULT_AHU_SHEET = "ahu_companies_cleaned_merge"

TARGET_CATEGORIES = [
    "AHU Only",
    "BUMN + AHU",
    "BUMN Only",
    "IDX + AHU",
    "IDX + BUMN + AHU",
]

ADHOC_AHU_NAME_ALIASES = ["Nama Perusahaan AHU"]
ADHOC_ADDRESS_ALIASES = ["Alamat Lengkap"]
ADHOC_PAIR_CATEGORY_ALIASES = ["Pair Category"]

SOURCE_NAME_ALIASES = ["nama", "Nama"]
SOURCE_CITY_ALIASES = ["kota", "Kota"]
SOURCE_PROVINCE_ALIASES = ["provinsi", "Provinsi", "prov", "Prov"]


@dataclass
class SourceLocation:
    city: str
    province: str
    source_name: str
    ambiguous: bool = False


def clean_text(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ").strip()
    return re.sub(r"\s+", " ", text)


def normalize_key(value) -> str:
    text = clean_text(value).upper()
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_category(value) -> str:
    return re.sub(r"\s+", " ", clean_text(value).upper())


def resolve_column(header: list[str], aliases: list[str], label: str) -> int:
    normalized_header = {normalize_key(name): idx for idx, name in enumerate(header)}
    for alias in aliases:
        idx = normalized_header.get(normalize_key(alias))
        if idx is not None:
            return idx
    raise ValueError(f"Kolom '{label}' tidak ditemukan. Alias dicari: {aliases}. Header tersedia: {header}")


def get_cell(row: list, idx: int):
    return row[idx] if idx < len(row) else None


def append_city_province(existing_address: str, city: str, province: str) -> tuple[str, list[str]]:
    address = clean_text(existing_address)
    address_key = normalize_key(address)
    parts = [address] if address else []
    appended = []

    for location_part in [clean_text(city), clean_text(province)]:
        if not location_part:
            continue
        location_key = normalize_key(location_part)
        if address_key and location_key and location_key in address_key:
            continue
        parts.append(location_part)
        appended.append(location_part)

    return ", ".join(parts), appended


def build_source_lookup(source_path: Path, sheet_name: str, source_limit: int | None = None):
    lookup: dict[str, SourceLocation] = {}
    stats = Counter()

    workbook = load_workbook(source_path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Sheet source '{sheet_name}' tidak ada. Sheet tersedia: {workbook.sheetnames}")

        sheet = workbook[sheet_name]
        rows = sheet.iter_rows(values_only=True)
        header = [clean_text(value) for value in next(rows)]

        name_idx = resolve_column(header, SOURCE_NAME_ALIASES, "nama")
        city_idx = resolve_column(header, SOURCE_CITY_ALIASES, "kota")
        province_idx = resolve_column(header, SOURCE_PROVINCE_ALIASES, "provinsi")

        for source_row_number, row in enumerate(rows, start=2):
            if source_limit is not None and stats["source_rows"] >= source_limit:
                break

            stats["source_rows"] += 1
            name = clean_text(get_cell(row, name_idx))
            key = normalize_key(name)
            if not key:
                stats["source_blank_name"] += 1
                continue

            city = clean_text(get_cell(row, city_idx))
            province = clean_text(get_cell(row, province_idx))
            if not city and not province:
                stats["source_blank_location"] += 1
                continue

            existing = lookup.get(key)
            if existing is None:
                lookup[key] = SourceLocation(city=city, province=province, source_name=name)
                stats["lookup_rows"] += 1
                continue

            old_location_key = (normalize_key(existing.city), normalize_key(existing.province))
            new_location_key = (normalize_key(city), normalize_key(province))
            if old_location_key == new_location_key:
                stats["duplicate_same_location"] += 1
                continue

            existing.ambiguous = True
            stats["duplicate_conflict_location"] += 1
            if stats["duplicate_conflict_location"] <= 5:
                print(
                    "Ambiguous source name:",
                    name,
                    "| first=",
                    f"{existing.city}, {existing.province}",
                    "| row",
                    source_row_number,
                    "=",
                    f"{city}, {province}",
                )
    finally:
        workbook.close()

    return lookup, stats


def copy_and_update_adhoc(
    adhoc_input: Path,
    output_path: Path,
    adhoc_sheet_name: str,
    source_lookup: dict[str, SourceLocation],
    target_categories: set[str],
    limit: int | None = None,
    progress_every: int = 50_000,
):
    stats = Counter()

    input_workbook = load_workbook(adhoc_input, read_only=True, data_only=False)
    output_workbook = Workbook(write_only=True)

    try:
        if adhoc_sheet_name not in input_workbook.sheetnames:
            raise ValueError(f"Sheet Adhoc '{adhoc_sheet_name}' tidak ada. Sheet tersedia: {input_workbook.sheetnames}")

        for sheet_name in input_workbook.sheetnames:
            input_sheet = input_workbook[sheet_name]
            output_sheet = output_workbook.create_sheet(title=sheet_name)
            rows = input_sheet.iter_rows(values_only=True)

            try:
                header_row = next(rows)
            except StopIteration:
                continue

            header = [clean_text(value) for value in header_row]
            output_sheet.append(list(header_row))

            is_main_sheet = sheet_name == adhoc_sheet_name
            if not is_main_sheet:
                for row in rows:
                    output_sheet.append(list(row))
                continue

            ahu_name_idx = resolve_column(header, ADHOC_AHU_NAME_ALIASES, "Nama Perusahaan AHU")
            address_idx = resolve_column(header, ADHOC_ADDRESS_ALIASES, "Alamat Lengkap")
            pair_category_idx = resolve_column(header, ADHOC_PAIR_CATEGORY_ALIASES, "Pair Category")

            for row in rows:
                if limit is not None and stats["adhoc_rows"] >= limit:
                    break

                values = list(row)
                if len(values) < len(header):
                    values.extend([None] * (len(header) - len(values)))

                stats["adhoc_rows"] += 1
                category_key = normalize_category(get_cell(values, pair_category_idx))

                if category_key in target_categories:
                    stats["target_category_rows"] += 1
                    ahu_name = clean_text(get_cell(values, ahu_name_idx))
                    lookup_key = normalize_key(ahu_name)

                    if not lookup_key:
                        stats["blank_ahu_name"] += 1
                    else:
                        source_location = source_lookup.get(lookup_key)
                        if source_location is None:
                            stats["no_source_match"] += 1
                        elif source_location.ambiguous:
                            stats["ambiguous_source_match"] += 1
                        elif not source_location.city and not source_location.province:
                            stats["source_match_blank_location"] += 1
                        else:
                            old_address = clean_text(get_cell(values, address_idx))
                            new_address, appended_parts = append_city_province(
                                old_address,
                                source_location.city,
                                source_location.province,
                            )
                            if appended_parts:
                                values[address_idx] = new_address
                                stats["updated_rows"] += 1
                                stats["appended_location_parts"] += len(appended_parts)
                            else:
                                stats["location_already_in_address"] += 1

                output_sheet.append(values)

                if progress_every and stats["adhoc_rows"] % progress_every == 0:
                    print(
                        f"Processed Adhoc rows: {stats['adhoc_rows']:,} | "
                        f"target: {stats['target_category_rows']:,} | "
                        f"updated: {stats['updated_rows']:,}"
                    )

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_workbook.save(output_path)
    finally:
        input_workbook.close()

    return stats


def parse_categories(value: str | None) -> set[str]:
    if not value:
        return {normalize_category(category) for category in TARGET_CATEGORIES}
    return {normalize_category(part) for part in value.split("|") if clean_text(part)}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Append kota + provinsi dari source AHU ke kolom Alamat Lengkap Adhoc "
            "untuk kategori AHU/BUMN/IDX tertentu."
        )
    )
    parser.add_argument("--adhoc-input", default=str(DEFAULT_ADHOC_INPUT), help="Input Adhoc .xlsx.")
    parser.add_argument("--adhoc-sheet", default=DEFAULT_ADHOC_SHEET, help="Sheet utama Adhoc.")
    parser.add_argument("--ahu-source", default=str(DEFAULT_AHU_SOURCE), help="Source Company Name AHU .xlsx.")
    parser.add_argument("--ahu-sheet", default=DEFAULT_AHU_SHEET, help="Sheet source AHU.")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="Output Adhoc baru .xlsx.")
    parser.add_argument(
        "--target-categories",
        default=None,
        help="Override kategori target, pisahkan dengan |. Default: kategori AHU/BUMN/IDX sesuai request.",
    )
    parser.add_argument("--limit", type=int, default=None, help="Limit rows Adhoc untuk testing.")
    parser.add_argument("--source-limit", type=int, default=None, help="Limit rows source AHU untuk testing.")
    parser.add_argument("--progress-every", type=int, default=50_000, help="Print progress per N row Adhoc.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output kalau sudah ada.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    adhoc_input = Path(args.adhoc_input)
    ahu_source = Path(args.ahu_source)
    output = Path(args.output)
    target_categories = parse_categories(args.target_categories)

    if output.exists() and not args.overwrite:
        raise FileExistsError(f"Output sudah ada: {output}. Pakai --overwrite kalau ingin ganti.")

    print(f"Adhoc input: {adhoc_input}")
    print(f"AHU source: {ahu_source}")
    print(f"Output: {output}")
    print("Target categories:", ", ".join(sorted(target_categories)))

    print("Building AHU lookup...")
    source_lookup, source_stats = build_source_lookup(
        ahu_source,
        args.ahu_sheet,
        source_limit=args.source_limit,
    )
    print("Source lookup stats:")
    for key, value in source_stats.items():
        print(f"  {key}: {value:,}")
    print(f"  lookup_keys_total: {len(source_lookup):,}")

    print("Copying Adhoc and appending kota/provinsi...")
    adhoc_stats = copy_and_update_adhoc(
        adhoc_input=adhoc_input,
        output_path=output,
        adhoc_sheet_name=args.adhoc_sheet,
        source_lookup=source_lookup,
        target_categories=target_categories,
        limit=args.limit,
        progress_every=args.progress_every,
    )

    print("Adhoc update stats:")
    for key, value in adhoc_stats.items():
        print(f"  {key}: {value:,}")
    print(f"Saved: {output}")


if __name__ == "__main__":
    main()
