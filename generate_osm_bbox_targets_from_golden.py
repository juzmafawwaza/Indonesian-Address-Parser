from __future__ import annotations

import argparse
import json
import re
import time
import unicodedata
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_GOLDEN = BASE_DIR / "Golden Data Postcode v2.xlsx"
DEFAULT_OUTPUT = BASE_DIR / "osm_bbox_targets_generated_from_golden.csv"
DEFAULT_LOG_OUTPUT = BASE_DIR / "osm_bbox_targets_generated_log.csv"

NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"
USER_AGENT = "VICTUS-AddressParsingBBoxGenerator/0.1"

PROVINCE_ALIASES = {
    "DKI JAKARTA": ["DKI Jakarta", "Jakarta"],
    "DAERAH ISTIMEWA YOGYAKARTA": ["Daerah Istimewa Yogyakarta", "Yogyakarta"],
    "DI YOGYAKARTA": ["Daerah Istimewa Yogyakarta", "Yogyakarta"],
}


def norm_key(value) -> str:
    text = "" if pd.isna(value) else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = re.sub(r"[^A-Za-z0-9]+", " ", text.upper())
    return re.sub(r"\s+", " ", text).strip()


def titleish(value: str) -> str:
    text = re.sub(r"\s+", " ", str(value or "")).strip().lower()
    small_words = {"dan", "di", "ke"}
    words = []
    for word in text.split():
        words.append(word if word in small_words else word.capitalize())
    return " ".join(words)


def clean_admin_name(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip()


def city_core(kota_kab: str) -> str:
    text = clean_admin_name(kota_kab)
    text = re.sub(r"\bKEP\.\s*", "KEPULAUAN ", text, flags=re.IGNORECASE)
    text = re.sub(r"^KAB(?:\.|UPATEN)?\s+ADM(?:\.|INISTRASI)?\s+", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^KOTA\s+ADM(?:\.|INISTRASI)?\s+", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^KAB(?:\.|UPATEN)?\s+", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^KOTA\s+", "", text, flags=re.IGNORECASE)
    return clean_admin_name(text)


def expanded_city_names(kota_kab: str) -> list[str]:
    raw = clean_admin_name(kota_kab)
    core = city_core(raw)
    names = []

    if re.match(r"^KAB", raw, flags=re.IGNORECASE):
        if re.match(r"^KAB(?:\.|UPATEN)?\s+ADM", raw, flags=re.IGNORECASE):
            names.extend([core, f"Kabupaten Administrasi {core}", f"Kabupaten {core}", f"{core} Regency"])
        else:
            names.extend([f"Kabupaten {core}", core, f"{core} Regency"])
    elif re.match(r"^KOTA\s+ADM", raw, flags=re.IGNORECASE):
        names.extend([core, f"Kota Administrasi {core}", f"{core} City"])
    elif re.match(r"^KOTA", raw, flags=re.IGNORECASE):
        names.extend([f"Kota {core}", core, f"{core} City"])
    else:
        names.extend([raw, core])

    unique = []
    seen = set()
    for name in names:
        key = norm_key(name)
        if key and key not in seen:
            seen.add(key)
            unique.append(titleish(name))
    return unique


def province_names(provinsi: str) -> list[str]:
    raw = clean_admin_name(provinsi)
    names = PROVINCE_ALIASES.get(norm_key(raw), [raw])
    unique = []
    seen = set()
    for name in names:
        key = norm_key(name)
        if key and key not in seen:
            seen.add(key)
            unique.append(titleish(name))
    return unique


def query_variants(kota_kab: str, provinsi: str) -> list[str]:
    queries = []
    for city in expanded_city_names(kota_kab):
        for province in province_names(provinsi):
            queries.append(f"{city}, {province}, Indonesia")
        queries.append(f"{city}, Indonesia")

    unique = []
    seen = set()
    for query in queries:
        key = norm_key(query)
        if key and key not in seen:
            seen.add(key)
            unique.append(query)
    return unique


def load_golden_targets(path: Path, sheet_name: str) -> pd.DataFrame:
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
        if key in {"KOTA KAB", "KOTA KABUPATEN", "KAB KOTA"}:
            rename[col] = "Kota/Kab"
        elif key == "PROVINSI":
            rename[col] = "Provinsi"
    df = df.rename(columns=rename)

    missing = [col for col in ["Kota/Kab", "Provinsi"] if col not in df.columns]
    if missing:
        raise ValueError(f"Kolom Golden belum lengkap: {missing}")

    out = df[["Kota/Kab", "Provinsi"]].fillna("").drop_duplicates()
    out["Kota/Kab"] = out["Kota/Kab"].map(clean_admin_name)
    out["Provinsi"] = out["Provinsi"].map(clean_admin_name)
    out = out[out["Kota/Kab"].ne("") & out["Provinsi"].ne("")]
    out["label"] = out["Kota/Kab"]
    out["target_key"] = out.apply(lambda row: norm_key(f"{row['Kota/Kab']}|{row['Provinsi']}"), axis=1)
    return out.sort_values(["Provinsi", "Kota/Kab"]).reset_index(drop=True)


def existing_success_keys(path: Path) -> set[str]:
    if not path.exists():
        return set()
    df = pd.read_csv(path, dtype=str).fillna("")
    if "target_key" not in df.columns:
        return set()
    return {norm_key(value) for value in df["target_key"] if norm_key(value)}


def filter_targets(df: pd.DataFrame, args) -> pd.DataFrame:
    if args.only_provinsi:
        wanted = {norm_key(x) for x in args.only_provinsi.split(";") if norm_key(x)}
        df = df[df["Provinsi"].map(norm_key).isin(wanted)]

    if args.only_labels:
        wanted = {norm_key(x) for x in args.only_labels.split(";") if norm_key(x)}
        df = df[df["label"].map(norm_key).isin(wanted)]

    if args.append and args.skip_existing:
        done = existing_success_keys(Path(args.output))
        df = df[~df["target_key"].isin(done)]

    if args.start_at:
        start_key = norm_key(args.start_at)
        matches = df.index[df["label"].map(norm_key).eq(start_key)].tolist()
        if matches:
            df = df.loc[matches[0] :]

    if args.limit and args.limit > 0:
        df = df.head(args.limit)
    return df.reset_index(drop=True)


def call_nominatim(query: str, timeout: int) -> list[dict]:
    params = {
        "q": query,
        "format": "jsonv2",
        "addressdetails": 1,
        "limit": 5,
        "countrycodes": "id",
    }
    url = NOMINATIM_URL + "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Referer": "https://openstreetmap.org/",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as response:
        return json.load(response)


def result_score(result: dict, kota_kab: str, provinsi: str) -> int:
    display = norm_key(result.get("display_name", ""))
    category = norm_key(result.get("category") or result.get("class", ""))
    result_type = norm_key(result.get("type", ""))
    core = norm_key(city_core(kota_kab))
    province_keys = {norm_key(x) for x in province_names(provinsi)}

    score = 0
    if core and re.search(rf"\b{re.escape(core)}\b", display):
        score += 50
    if any(province and re.search(rf"\b{re.escape(province)}\b", display) for province in province_keys):
        score += 25
    if "INDONESIA" in display:
        score += 15
    if category == "BOUNDARY":
        score += 30
    if result_type == "ADMINISTRATIVE":
        score += 30
    if category == "PLACE":
        score += 8
    if result_type in {"CITY", "COUNTY", "TOWN", "STATE_DISTRICT"}:
        score += 8

    try:
        score += min(10, int(float(result.get("importance", 0)) * 10))
    except ValueError:
        pass
    return score


def best_result(results: list[dict], kota_kab: str, provinsi: str) -> tuple[dict | None, int]:
    candidates = []
    for result in results:
        if not result.get("boundingbox"):
            continue
        category = norm_key(result.get("category") or result.get("class", ""))
        result_type = norm_key(result.get("type", ""))
        if category not in {"BOUNDARY", "PLACE"}:
            continue
        if category == "PLACE" and result_type not in {"CITY", "COUNTY", "TOWN", "STATE_DISTRICT"}:
            continue
        try:
            south, west, north, east = bbox_from_result(result)
        except Exception:
            continue
        if bbox_area(south, west, north, east) < 0.00001:
            continue
        candidates.append(result)
    if not candidates:
        return None, 0
    scored = [(result_score(result, kota_kab, provinsi), result) for result in candidates]
    scored.sort(key=lambda item: item[0], reverse=True)
    return scored[0][1], scored[0][0]


def bbox_from_result(result: dict) -> tuple[float, float, float, float]:
    south, north, west, east = [float(x) for x in result["boundingbox"]]
    return south, west, north, east


def bbox_area(south: float, west: float, north: float, east: float) -> float:
    return max(0.0, north - south) * max(0.0, east - west)


def geocode_target(row: dict, timeout: int, sleep: float) -> dict:
    queries = query_variants(row["Kota/Kab"], row["Provinsi"])
    errors = []
    for query in queries:
        try:
            results = call_nominatim(query, timeout=timeout)
        except Exception as exc:
            errors.append(f"{query}: {exc}")
            time.sleep(max(0.0, sleep))
            continue

        result, score = best_result(results, row["Kota/Kab"], row["Provinsi"])
        time.sleep(max(0.0, sleep))
        if result is None:
            continue

        south, west, north, east = bbox_from_result(result)
        return {
            "target_key": row["target_key"],
            "label": row["label"],
            "Kota/Kab": row["Kota/Kab"],
            "Provinsi": row["Provinsi"],
            "south": south,
            "west": west,
            "north": north,
            "east": east,
            "bbox_area": bbox_area(south, west, north, east),
            "query_status": "ok",
            "query_used": query,
            "score": score,
            "osm_type": result.get("osm_type", ""),
            "osm_id": result.get("osm_id", ""),
            "category": result.get("category") or result.get("class", ""),
            "type": result.get("type", ""),
            "display_name": result.get("display_name", ""),
            "error": "",
        }

    return {
        "target_key": row["target_key"],
        "label": row["label"],
        "Kota/Kab": row["Kota/Kab"],
        "Provinsi": row["Provinsi"],
        "south": "",
        "west": "",
        "north": "",
        "east": "",
        "bbox_area": "",
        "query_status": "no_match",
        "query_used": " | ".join(queries[:3]),
        "score": "",
        "osm_type": "",
        "osm_id": "",
        "category": "",
        "type": "",
        "display_name": "",
        "error": " ; ".join(errors[-3:]),
    }


def merge_success(output: Path, new_rows: pd.DataFrame, append: bool) -> pd.DataFrame:
    frames = []
    if append and output.exists():
        frames.append(pd.read_csv(output, dtype=str).fillna(""))
    if not new_rows.empty:
        frames.append(new_rows)
    if not frames:
        return pd.DataFrame()

    merged = pd.concat(frames, ignore_index=True).fillna("")
    merged = merged[merged["query_status"].eq("ok")]
    merged = merged.drop_duplicates(subset=["target_key"], keep="last")
    merged = merged.sort_values(["Provinsi", "Kota/Kab"]).reset_index(drop=True)
    output.parent.mkdir(parents=True, exist_ok=True)
    merged.to_csv(output, index=False, encoding="utf-8-sig")
    return merged


def append_log(log_output: Path, rows: pd.DataFrame) -> None:
    if rows.empty:
        return
    log_output.parent.mkdir(parents=True, exist_ok=True)
    if log_output.exists():
        old = pd.read_csv(log_output, dtype=str).fillna("")
        rows = pd.concat([old, rows], ignore_index=True)
    rows.to_csv(log_output, index=False, encoding="utf-8-sig")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Generate OSM bbox target CSV from Golden Kota/Kab + Provinsi.")
    parser.add_argument("--golden", default=str(DEFAULT_GOLDEN), help="Golden postcode .xlsx/.csv path.")
    parser.add_argument("--sheet", default="Kode Pos", help="Golden workbook sheet name.")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help="Successful bbox CSV output.")
    parser.add_argument("--log-output", default=str(DEFAULT_LOG_OUTPUT), help="Attempt log CSV output.")
    parser.add_argument("--only-provinsi", default="", help="Semicolon-separated provinsi filter.")
    parser.add_argument("--only-labels", default="", help="Semicolon-separated Kota/Kab labels filter.")
    parser.add_argument("--start-at", default="", help="Start processing from this Kota/Kab label.")
    parser.add_argument("--limit", type=int, default=10, help="Max targets to process in this run. Use 0 for all.")
    parser.add_argument("--append", action="store_true", help="Append successful bboxes to existing output.")
    parser.add_argument("--skip-existing", action="store_true", help="Skip labels already present in output.")
    parser.add_argument("--timeout", type=int, default=60, help="Nominatim request timeout seconds.")
    parser.add_argument("--sleep", type=float, default=1.2, help="Pause seconds after each Nominatim request.")
    parser.add_argument("--dry-run", action="store_true", help="Print selected targets without calling Nominatim.")
    parser.add_argument("--save-each", action="store_true", help="Save output/log after each target, useful for long runs.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    all_targets = load_golden_targets(Path(args.golden), args.sheet)
    targets = filter_targets(all_targets, args)

    print(f"All Golden Kota/Kab targets: {len(all_targets)}")
    print(f"Selected targets this run: {len(targets)}")

    if args.dry_run:
        print(targets[["label", "Provinsi"]].head(30).to_string(index=False))
        return

    rows = []
    success = pd.DataFrame()
    for i, row in enumerate(targets.to_dict("records"), start=1):
        print(f"[{i}/{len(targets)}] {row['label']} - {row['Provinsi']}")
        result = geocode_target(row, timeout=args.timeout, sleep=args.sleep)
        rows.append(result)
        print(f"  {result['query_status']} {result.get('south', '')},{result.get('west', '')},{result.get('north', '')},{result.get('east', '')}")
        if args.save_each:
            one_row = pd.DataFrame([result])
            success = merge_success(Path(args.output), one_row, append=True)
            append_log(Path(args.log_output), one_row)

    run_df = pd.DataFrame(rows)
    if not args.save_each:
        success = merge_success(Path(args.output), run_df, append=args.append)
        append_log(Path(args.log_output), run_df)

    ok_count = int(run_df["query_status"].eq("ok").sum()) if not run_df.empty else 0
    print(f"\nRun success: {ok_count}/{len(run_df)}")
    print(f"Total saved success rows: {len(success)}")
    print(f"Saved: {args.output}")
    print(f"Log: {args.log_output}")


if __name__ == "__main__":
    main()
