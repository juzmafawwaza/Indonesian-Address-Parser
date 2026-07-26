from __future__ import annotations

import argparse
import json
import re
import time
import unicodedata
import urllib.parse
import urllib.request
from collections import defaultdict
from pathlib import Path

import pandas as pd


DEFAULT_POSTCODE_MASTER = Path(__file__).with_name("Golden Data Postcode v2.xlsx")
DEFAULT_OUTPUT = Path(__file__).with_name("osm_street_golden_index_sample.csv")
DEFAULT_BBOX_FILE = Path(__file__).with_name("osm_bbox_targets.csv")

DEFAULT_AREAS = [
    "Kabupaten Kediri",
]

DEFAULT_BBOXES = [
    # label:south,west,north,east
    "Jakarta Pusat:-6.23,106.77,-6.13,106.88",
    "Bandar Lampung:-5.48,105.20,-5.35,105.35",
    "Bandung Central:-6.96,107.58,-6.88,107.66",
]

OVERPASS_URL = "https://overpass-api.de/api/interpreter"

INDEX_COLUMNS = [
    "street_source",
    "street_raw_examples",
    "street_normalize",
    "Kodepos",
    "Kode Kemendagri",
    "Kode DATI II",
    "Kelurahan",
    "Kecamatan",
    "Kota/Kab",
    "Provinsi",
    "golden_candidate_count",
    "golden_match_status",
    "osm_object_count",
    "osm_area_queries",
    "osm_addr_city_examples",
    "osm_addr_suburb_examples",
    "osm_housenumber_examples",
    "osm_name_examples",
]


def norm_key(value) -> str:
    text = "" if pd.isna(value) else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = re.sub(r"[^A-Za-z0-9]+", " ", text.upper())
    return re.sub(r"\s+", " ", text).strip()


def normalize_street(value) -> str:
    raw = "" if pd.isna(value) else str(value)
    raw = re.split(r"[,;]", raw, maxsplit=1)[0]
    text = norm_key(raw)
    text = re.sub(r"\bJLN?\b", "JALAN", text)
    text = re.sub(r"\bJL\b", "JALAN", text)
    text = re.split(
        r"\b(?:NO|NOMOR|RT|RW|KEL|KELURAHAN|DESA|KEC|KECAMATAN|KAB|KABUPATEN|KOTA|PROV|PROVINSI|BLOK|KAV|KAVLING|LANTAI|LT)\b",
        text,
        maxsplit=1,
    )[0]
    text = re.sub(r"\bDR\b", "DOKTOR", text)
    text = re.sub(r"\bPROF\b", "PROF", text)
    text = re.sub(r"\s+", " ", text).strip()
    if text and not text.startswith("JALAN "):
        text = "JALAN " + text
    return text


def clean_postcode(value) -> str:
    text = "" if pd.isna(value) else str(value)
    digits = re.sub(r"\D+", "", text)
    if not digits:
        return ""
    return digits.zfill(5)[-5:]


def load_golden(path: Path, sheet_name: str = "Kode Pos") -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xls"}:
        df = pd.read_excel(path, sheet_name=sheet_name, dtype=str)
    elif suffix == ".csv":
        df = pd.read_csv(path, dtype=str)
    else:
        raise ValueError("Golden data harus .xlsx, .xls, atau .csv")

    rename = {}
    for col in df.columns:
        key = norm_key(col)
        if key in {"KODE POS", "KODEPOS", "POSTCODE"}:
            rename[col] = "Kodepos"
        elif key == "KODE KEMENDAGRI":
            rename[col] = "Kode Kemendagri"
        elif key in {"KODE DATI II", "DATI II", "KODE DATI 2"}:
            rename[col] = "Kode DATI II"
        elif key == "KELURAHAN":
            rename[col] = "Kelurahan"
        elif key == "KECAMATAN":
            rename[col] = "Kecamatan"
        elif key in {"KOTA KAB", "KOTA KABUPATEN", "KAB KOTA"}:
            rename[col] = "Kota/Kab"
        elif key == "PROVINSI":
            rename[col] = "Provinsi"
    df = df.rename(columns=rename)

    required = [
        "Kodepos",
        "Kode Kemendagri",
        "Kode DATI II",
        "Kelurahan",
        "Kecamatan",
        "Kota/Kab",
        "Provinsi",
    ]
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError(f"Kolom Golden belum lengkap: {missing}")

    df = df[required].fillna("").astype(str)
    df["Kodepos"] = df["Kodepos"].apply(clean_postcode)
    df["Kode DATI II"] = df["Kode DATI II"].apply(lambda x: x.zfill(4) if x.isdigit() else x)
    return df[df["Kodepos"].ne("")].reset_index(drop=True)


def common_or_blank(values) -> str:
    clean = sorted({str(value) for value in values if str(value)})
    return clean[0] if len(clean) == 1 else ""


def summarize_golden(golden_by_postcode: dict[str, pd.DataFrame], postcode: str) -> dict:
    candidates = golden_by_postcode.get(postcode)
    if candidates is None or candidates.empty:
        return {
            "Kode Kemendagri": "",
            "Kode DATI II": "",
            "Kelurahan": "",
            "Kecamatan": "",
            "Kota/Kab": "",
            "Provinsi": "",
            "golden_candidate_count": 0,
            "golden_match_status": "postcode_not_found",
        }

    return {
        "Kode Kemendagri": common_or_blank(candidates["Kode Kemendagri"]),
        "Kode DATI II": common_or_blank(candidates["Kode DATI II"]),
        "Kelurahan": common_or_blank(candidates["Kelurahan"]),
        "Kecamatan": common_or_blank(candidates["Kecamatan"]),
        "Kota/Kab": common_or_blank(candidates["Kota/Kab"]),
        "Provinsi": common_or_blank(candidates["Provinsi"]),
        "golden_candidate_count": len(candidates),
        "golden_match_status": "postcode_unique" if len(candidates) == 1 else "postcode_multiple",
    }


def build_overpass_query(area_name: str, timeout: int) -> str:
    escaped = area_name.replace('"', '\\"')
    return f"""
[out:json][timeout:{timeout}];
area["boundary"="administrative"]["name"="{escaped}"]->.searchArea;
(
  node["addr:street"]["addr:postcode"](area.searchArea);
  way["addr:street"]["addr:postcode"](area.searchArea);
  relation["addr:street"]["addr:postcode"](area.searchArea);
);
out tags center;
"""


def build_bbox_query(label: str, bbox: tuple[float, float, float, float], timeout: int) -> str:
    south, west, north, east = bbox
    return f"""
[out:json][timeout:{timeout}];
(
  node["addr:street"]["addr:postcode"]({south},{west},{north},{east});
  way["addr:street"]["addr:postcode"]({south},{west},{north},{east});
  relation["addr:street"]["addr:postcode"]({south},{west},{north},{east});
);
out tags center;
"""


def query_overpass(area_name: str, timeout: int = 180) -> list[dict]:
    query = build_overpass_query(area_name, timeout)
    data = urllib.parse.urlencode({"data": query}).encode("utf-8")
    req = urllib.request.Request(
        OVERPASS_URL,
        data=data,
        headers={"User-Agent": "AddressParserStreetIndex/0.1"},
    )
    with urllib.request.urlopen(req, timeout=timeout + 30) as response:
        payload = json.load(response)
    return payload.get("elements", [])


def query_overpass_bbox(label: str, bbox: tuple[float, float, float, float], timeout: int = 180) -> list[dict]:
    query = build_bbox_query(label, bbox, timeout)
    data = urllib.parse.urlencode({"data": query}).encode("utf-8")
    req = urllib.request.Request(
        OVERPASS_URL,
        data=data,
        headers={"User-Agent": "AddressParserStreetIndex/0.1"},
    )
    with urllib.request.urlopen(req, timeout=timeout + 30) as response:
        payload = json.load(response)
    return payload.get("elements", [])


def query_with_retries(query_func, *query_args, retries: int, retry_sleep: float, **query_kwargs) -> list[dict]:
    last_error = None
    for attempt in range(retries + 1):
        try:
            return query_func(*query_args, **query_kwargs)
        except Exception as exc:
            last_error = exc
            if attempt >= retries:
                break
            wait_seconds = retry_sleep * (attempt + 1)
            print(f"  retry {attempt + 1}/{retries} after error: {exc}")
            print(f"  sleeping {wait_seconds:.0f}s before retry")
            time.sleep(wait_seconds)
    raise last_error


def extract_osm_records(area_name: str, elements: list[dict]) -> list[dict]:
    records = []
    for element in elements:
        tags = element.get("tags") or {}
        street_raw = tags.get("addr:street", "")
        postcode = clean_postcode(tags.get("addr:postcode", ""))
        street_normalize = normalize_street(street_raw)
        if not street_raw or not street_normalize or not postcode:
            continue
        records.append(
            {
                "street_source": "OpenStreetMap addr:street + addr:postcode via Overpass",
                "osm_area_query": area_name,
                "osm_object_type": element.get("type", ""),
                "osm_id": element.get("id", ""),
                "street_raw": street_raw,
                "street_normalize": street_normalize,
                "postcode": postcode,
                "addr_city": tags.get("addr:city", ""),
                "addr_suburb": tags.get("addr:suburb", ""),
                "addr_housenumber": tags.get("addr:housenumber", ""),
                "osm_name": tags.get("name", ""),
            }
        )
    return records


def dedupe_streets(records: list[dict], golden_by_postcode: dict[str, pd.DataFrame]) -> pd.DataFrame:
    grouped = defaultdict(list)
    for rec in records:
        grouped[(rec["street_normalize"], rec["postcode"])].append(rec)

    rows = []
    for (street_normalize, postcode), group in sorted(grouped.items()):
        street_raw_values = sorted({g["street_raw"] for g in group if g["street_raw"]})
        area_values = sorted({g["osm_area_query"] for g in group if g["osm_area_query"]})
        city_values = sorted({g["addr_city"] for g in group if g["addr_city"]})
        suburb_values = sorted({g["addr_suburb"] for g in group if g["addr_suburb"]})
        housenumber_values = sorted({g["addr_housenumber"] for g in group if g["addr_housenumber"]})
        osm_name_values = sorted({g["osm_name"] for g in group if g["osm_name"]})

        golden = summarize_golden(golden_by_postcode, postcode)
        rows.append(
            {
                "street_source": "OpenStreetMap",
                "street_raw_examples": " | ".join(street_raw_values[:5]),
                "street_normalize": street_normalize,
                "Kodepos": postcode,
                "Kode Kemendagri": golden["Kode Kemendagri"],
                "Kode DATI II": golden["Kode DATI II"],
                "Kelurahan": golden["Kelurahan"],
                "Kecamatan": golden["Kecamatan"],
                "Kota/Kab": golden["Kota/Kab"],
                "Provinsi": golden["Provinsi"],
                "golden_candidate_count": golden["golden_candidate_count"],
                "golden_match_status": golden["golden_match_status"],
                "osm_object_count": len(group),
                "osm_area_queries": " | ".join(area_values),
                "osm_addr_city_examples": " | ".join(city_values[:5]),
                "osm_addr_suburb_examples": " | ".join(suburb_values[:5]),
                "osm_housenumber_examples": " | ".join(housenumber_values[:8]),
                "osm_name_examples": " | ".join(osm_name_values),
            }
        )
    return pd.DataFrame(rows)


def split_examples(value) -> list[str]:
    text = "" if pd.isna(value) else str(value)
    return [part.strip() for part in text.split("|") if part.strip()]


def join_unique(values, limit: int | None = None) -> str:
    unique = []
    seen = set()
    for value in values:
        for part in split_examples(value):
            key = norm_key(part)
            if not key or key in seen:
                continue
            seen.add(key)
            unique.append(part)
    if limit is not None:
        unique = unique[:limit]
    return " | ".join(unique)


def max_int(values) -> int:
    nums = []
    for value in values:
        try:
            nums.append(int(float(str(value))))
        except ValueError:
            continue
    return max(nums) if nums else 0


def merge_index_frames(frames: list[pd.DataFrame], golden_by_postcode: dict[str, pd.DataFrame]) -> pd.DataFrame:
    clean_frames = []
    for frame in frames:
        if frame is None or frame.empty:
            continue
        frame = frame.copy()
        for col in INDEX_COLUMNS:
            if col not in frame.columns:
                frame[col] = ""
        frame["street_normalize"] = frame["street_normalize"].map(normalize_street)
        frame["Kodepos"] = frame["Kodepos"].map(clean_postcode)
        frame = frame[frame["street_normalize"].ne("") & frame["Kodepos"].ne("")]
        clean_frames.append(frame[INDEX_COLUMNS])

    if not clean_frames:
        return pd.DataFrame(columns=INDEX_COLUMNS)

    merged = pd.concat(clean_frames, ignore_index=True).fillna("")
    rows = []
    for (street_normalize, postcode), group in sorted(merged.groupby(["street_normalize", "Kodepos"])):
        golden = summarize_golden(golden_by_postcode, postcode)
        rows.append(
            {
                "street_source": "OpenStreetMap",
                "street_raw_examples": join_unique(group["street_raw_examples"], limit=5),
                "street_normalize": street_normalize,
                "Kodepos": postcode,
                "Kode Kemendagri": golden["Kode Kemendagri"],
                "Kode DATI II": golden["Kode DATI II"],
                "Kelurahan": golden["Kelurahan"],
                "Kecamatan": golden["Kecamatan"],
                "Kota/Kab": golden["Kota/Kab"],
                "Provinsi": golden["Provinsi"],
                "golden_candidate_count": golden["golden_candidate_count"],
                "golden_match_status": golden["golden_match_status"],
                "osm_object_count": max_int(group["osm_object_count"]),
                "osm_area_queries": join_unique(group["osm_area_queries"]),
                "osm_addr_city_examples": join_unique(group["osm_addr_city_examples"], limit=5),
                "osm_addr_suburb_examples": join_unique(group["osm_addr_suburb_examples"], limit=5),
                "osm_housenumber_examples": join_unique(group["osm_housenumber_examples"], limit=8),
                "osm_name_examples": join_unique(group["osm_name_examples"]),
            }
        )
    return pd.DataFrame(rows, columns=INDEX_COLUMNS)


def save_index_result(
    new_result: pd.DataFrame,
    output: Path,
    golden_by_postcode: dict[str, pd.DataFrame],
    append: bool,
) -> pd.DataFrame:
    frames = []
    if append and output.exists():
        frames.append(pd.read_csv(output, dtype=str).fillna(""))
    frames.append(new_result)
    merged = merge_index_frames(frames, golden_by_postcode)
    output.parent.mkdir(parents=True, exist_ok=True)
    merged.to_csv(output, index=False, encoding="utf-8-sig")
    return merged


def parse_areas(value: str) -> list[str]:
    return [item.strip() for item in value.split(";") if item.strip()]


def parse_bboxes(value: str) -> list[tuple[str, tuple[float, float, float, float]]]:
    bboxes = []
    for item in value.split(";"):
        item = item.strip()
        if not item:
            continue
        if ":" not in item:
            raise ValueError(f"BBox harus format label:south,west,north,east. Got: {item}")
        label, coords = item.split(":", 1)
        parts = [float(x.strip()) for x in coords.split(",")]
        if len(parts) != 4:
            raise ValueError(f"BBox harus punya 4 angka. Got: {item}")
        bboxes.append((label.strip(), tuple(parts)))
    return bboxes


def load_bbox_file(path: Path) -> list[tuple[str, tuple[float, float, float, float]]]:
    if not path.exists():
        raise FileNotFoundError(f"BBox file tidak ketemu: {path}")
    df = pd.read_csv(path, dtype=str).fillna("")
    required = ["label", "south", "west", "north", "east"]
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError(f"Kolom bbox file kurang: {missing}")
    bboxes = []
    for row in df.to_dict("records"):
        label = row["label"].strip()
        if not label:
            continue
        bbox = (
            float(row["south"]),
            float(row["west"]),
            float(row["north"]),
            float(row["east"]),
        )
        bboxes.append((label, bbox))
    return bboxes


def filter_bboxes(
    bboxes: list[tuple[str, tuple[float, float, float, float]]],
    only_labels: str,
    limit: int,
) -> list[tuple[str, tuple[float, float, float, float]]]:
    if only_labels.strip():
        wanted = {norm_key(label) for label in parse_areas(only_labels)}
        bboxes = [(label, bbox) for label, bbox in bboxes if norm_key(label) in wanted]
    if limit and limit > 0:
        bboxes = bboxes[:limit]
    return bboxes


def load_existing_area_labels(output: Path) -> set[str]:
    if not output.exists():
        return set()
    df = pd.read_csv(output, dtype=str).fillna("")
    if "osm_area_queries" not in df.columns:
        return set()
    labels = set()
    for value in df["osm_area_queries"]:
        for label in split_examples(value):
            labels.add(norm_key(label))
    return labels


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Build OSM street + postcode index and align it with Golden Data.")
    parser.add_argument("--postcode-master", default=str(DEFAULT_POSTCODE_MASTER), help="Golden postcode .xlsx/.csv path.")
    parser.add_argument("--postcode-sheet", default="Kode Pos", help="Golden workbook sheet name.")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="Output CSV path.")
    parser.add_argument(
        "--areas",
        default=";".join(DEFAULT_AREAS),
        help="Semicolon-separated OSM admin area names to query.",
    )
    parser.add_argument(
        "--bboxes",
        default=";".join(DEFAULT_BBOXES),
        help="Semicolon-separated bbox queries: label:south,west,north,east.",
    )
    parser.add_argument(
        "--bbox-file",
        default="",
        help="Optional CSV with columns: label,south,west,north,east. If set, this replaces --bboxes.",
    )
    parser.add_argument(
        "--only-labels",
        default="",
        help="Optional semicolon-separated labels from --bbox-file to run.",
    )
    parser.add_argument("--limit", type=int, default=0, help="Only run the first N bbox jobs after filtering.")
    parser.add_argument("--append", action="store_true", help="Append to existing output and dedupe by Jalan + Kodepos.")
    parser.add_argument(
        "--skip-existing-labels",
        action="store_true",
        help="When --append is used, skip bbox labels already present in the output CSV.",
    )
    parser.add_argument("--save-each", action="store_true", help="Save output after each successful bbox/area job.")
    parser.add_argument("--retries", type=int, default=0, help="Retry each failed Overpass request N times.")
    parser.add_argument("--retry-sleep", type=float, default=300.0, help="Base seconds to wait before retrying.")
    parser.add_argument("--timeout", type=int, default=180, help="Overpass timeout seconds.")
    parser.add_argument("--sleep", type=float, default=3.0, help="Pause seconds between Overpass requests.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    output = Path(args.output)
    areas = parse_areas(args.areas)
    if args.bbox_file:
        bboxes = load_bbox_file(Path(args.bbox_file))
    else:
        bboxes = parse_bboxes(args.bboxes)
    bboxes = filter_bboxes(bboxes, args.only_labels, limit=0)
    if args.append and args.skip_existing_labels:
        existing_labels = load_existing_area_labels(output)
        bboxes = [(label, bbox) for label, bbox in bboxes if norm_key(label) not in existing_labels]
    if args.limit and args.limit > 0:
        bboxes = bboxes[: args.limit]

    golden = load_golden(Path(args.postcode_master), sheet_name=args.postcode_sheet)
    golden_by_postcode = {k: g.reset_index(drop=True) for k, g in golden.groupby("Kodepos")}

    all_records = []
    saved_result = pd.DataFrame(columns=INDEX_COLUMNS)
    total_jobs = len(bboxes) + len(areas)
    job_no = 0

    for label, bbox in bboxes:
        job_no += 1
        print(f"[{job_no}/{total_jobs}] Query OSM bbox: {label} {bbox}")
        try:
            elements = query_with_retries(
                query_overpass_bbox,
                label,
                bbox,
                timeout=args.timeout,
                retries=args.retries,
                retry_sleep=args.retry_sleep,
            )
        except Exception as exc:
            print(f"  failed: {exc}")
            continue
        records = extract_osm_records(label, elements)
        print(f"  elements={len(elements)} usable_addr_streets={len(records)}")
        if args.save_each:
            job_result = dedupe_streets(records, golden_by_postcode)
            saved_result = save_index_result(job_result, output, golden_by_postcode, append=True)
            print(f"  saved_total_rows={len(saved_result)}")
        else:
            all_records.extend(records)
        if job_no < total_jobs:
            time.sleep(args.sleep)

    for area in areas:
        job_no += 1
        print(f"[{job_no}/{total_jobs}] Query OSM area: {area}")
        try:
            elements = query_with_retries(
                query_overpass,
                area,
                timeout=args.timeout,
                retries=args.retries,
                retry_sleep=args.retry_sleep,
            )
        except Exception as exc:
            print(f"  failed: {exc}")
            continue
        records = extract_osm_records(area, elements)
        print(f"  elements={len(elements)} usable_addr_streets={len(records)}")
        if args.save_each:
            job_result = dedupe_streets(records, golden_by_postcode)
            saved_result = save_index_result(job_result, output, golden_by_postcode, append=True)
            print(f"  saved_total_rows={len(saved_result)}")
        else:
            all_records.extend(records)
        if job_no < total_jobs:
            time.sleep(args.sleep)

    if args.save_each:
        result = pd.read_csv(output, dtype=str).fillna("") if output.exists() else saved_result
    else:
        result = dedupe_streets(all_records, golden_by_postcode)
        result = save_index_result(result, output, golden_by_postcode, append=args.append)

    print(f"\nStreet rows: {len(result)}")
    print(f"Saved: {output}")


if __name__ == "__main__":
    main()
