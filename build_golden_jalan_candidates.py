from __future__ import annotations

import re
import unicodedata
from pathlib import Path

import pandas as pd


BASE_DIR = Path(__file__).resolve().parent
INPUT_OSM_INDEX = BASE_DIR / "osm_street_golden_index_sample.csv"
DEFAULT_POSTCODE_MASTER = BASE_DIR / "Golden Data Postcode v2.xlsx"
OUTPUT_CANDIDATES = BASE_DIR / "golden_jalan_candidates_from_osm.csv"
OUTPUT_LOCATION_CANDIDATES = BASE_DIR / "golden_location_candidates_from_osm.csv"


GOLDEN_COLUMNS = [
    "Jalan",
    "Kodepos",
    "Kode Kemendagri",
    "Kode DATI II",
    "Kelurahan",
    "Kecamatan",
    "Kota/Kab",
    "Provinsi",
]


LOCATION_COLUMNS = [
    "Lookup Type",
    "Lookup Key",
    "Jalan",
    "Nama Tempat",
    "Kodepos",
    "Kode Kemendagri",
    "Kode DATI II",
    "Kelurahan",
    "Kecamatan",
    "Kota/Kab",
    "Provinsi",
]


def clean_text(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def norm_key(value) -> str:
    text = "" if pd.isna(value) else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = re.sub(r"[^A-Za-z0-9]+", " ", text.upper())
    return re.sub(r"\s+", " ", text).strip()


def admin_core_key(value) -> str:
    text = norm_key(value)
    text = re.sub(r"\bKOTA\s+ADM(?:INISTRASI)?\b", " ", text)
    text = re.sub(r"\bKAB(?:UPATEN)?\b", " ", text)
    text = re.sub(r"\bKOTA\b", " ", text)
    text = re.sub(r"\bADM(?:INISTRASI)?\b", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def clean_postcode(value) -> str:
    digits = re.sub(r"\D+", "", clean_text(value))
    if not digits:
        return ""
    return digits.zfill(5)[-5:]


def load_golden(path: Path, sheet_name: str = "Kode Pos") -> dict[str, pd.DataFrame]:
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
    for col in ["Kelurahan", "Kecamatan", "Kota/Kab", "Provinsi"]:
        df[f"{col}_norm"] = df[col].apply(norm_key)
        df[f"{col}_core_norm"] = df[col].apply(admin_core_key)
    df = df[df["Kodepos"].ne("")].reset_index(drop=True)
    return {k: g.reset_index(drop=True) for k, g in df.groupby("Kodepos")}


def split_examples(value) -> list[str]:
    text = clean_text(value)
    return [part.strip() for part in text.split("|") if part.strip()]


def normalize_place_name(value) -> str:
    text = norm_key(value)
    text = re.sub(r"\bNO\b", "NOMOR", text)
    text = re.sub(r"\bLT\b", "LANTAI", text)
    text = re.sub(r"\bKAV\b", "KAVLING", text)
    return re.sub(r"\s+", " ", text).strip()


def is_probable_place_name(value) -> bool:
    key = normalize_place_name(value)
    if len(key) < 4:
        return False
    if not re.search(r"[A-Z]", key):
        return False
    if re.fullmatch(r"(?:NOMOR|NO|BLOK|RT|RW|KAVLING|LANTAI)?\s*[A-Z0-9 ./-]+", key) and not re.search(
        r"[A-Z]{3,}", key
    ):
        return False
    return True


def build_confidence(row: pd.Series) -> tuple[str, str, bool]:
    if row["golden_match_status"] == "postcode_not_found":
        return (
            "LOW",
            "Kodepos dari OSM belum ada di Golden, jadi belum bisa enrich wilayah.",
            False,
        )

    if int(row["jalan_candidate_count"]) == 1 and row["golden_match_status"] == "postcode_unique":
        return (
            "HIGH",
            "Nama jalan hanya punya satu kandidat dan kodepos unik di Golden.",
            True,
        )

    if int(row["jalan_kota_count"]) == 1 and row["golden_match_status"] == "postcode_unique":
        return (
            "MEDIUM",
            "Nama jalan punya beberapa kodepos, tetapi masih dalam kota/kab yang sama.",
            False,
        )

    if row["golden_match_status"] == "postcode_multiple":
        return (
            "MEDIUM_LOW",
            "Kodepos punya beberapa kandidat kelurahan di Golden, perlu konteks tambahan.",
            False,
        )

    return (
        "LOW",
        "Nama jalan punya beberapa kandidat wilayah, perlu kota/kecamatan/kodepos tambahan.",
        False,
    )


def build_jalan_candidates(df: pd.DataFrame) -> pd.DataFrame:
    df["Jalan"] = df["street_normalize"].map(clean_text)
    df["Kodepos"] = df["Kodepos"].map(clean_text)

    df = df[df["Jalan"].ne("") & df["Kodepos"].ne("")].copy()

    # Counts used when the input only contains a street name.
    df["jalan_candidate_count"] = df.groupby("Jalan")["Kodepos"].transform("nunique")
    df["jalan_kota_count"] = df.groupby("Jalan")["Kota/Kab"].transform(
        lambda s: s.replace("", pd.NA).dropna().nunique()
    )
    df["jalan_provinsi_count"] = df.groupby("Jalan")["Provinsi"].transform(
        lambda s: s.replace("", pd.NA).dropna().nunique()
    )

    confidence = df.apply(build_confidence, axis=1, result_type="expand")
    df["street_lookup_confidence"] = confidence[0]
    df["street_lookup_reason"] = confidence[1]
    df["safe_to_autofill_from_jalan_only"] = confidence[2]

    out_cols = GOLDEN_COLUMNS + [
        "safe_to_autofill_from_jalan_only",
        "street_lookup_confidence",
        "street_lookup_reason",
        "jalan_candidate_count",
        "jalan_kota_count",
        "jalan_provinsi_count",
        "golden_match_status",
        "golden_candidate_count",
        "osm_object_count",
        "street_source",
        "street_raw_examples",
        "osm_area_queries",
        "osm_addr_city_examples",
        "osm_addr_suburb_examples",
        "osm_housenumber_examples",
        "osm_name_examples",
    ]

    out = df[out_cols].sort_values(
        ["Jalan", "safe_to_autofill_from_jalan_only", "street_lookup_confidence", "Kodepos"],
        ascending=[True, False, True, True],
    )
    return out


def build_location_source_rows(street_candidates: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for row in street_candidates.to_dict("records"):
        street_key = clean_text(row["Jalan"])
        if street_key:
            rows.append(
                {
                    **row,
                    "Lookup Type": "JALAN",
                    "Lookup Key": street_key,
                    "Nama Tempat": "",
                    "source_examples": clean_text(row.get("street_raw_examples", "")),
                }
            )

        for name in split_examples(row.get("osm_name_examples", "")):
            name_key = normalize_place_name(name)
            if not is_probable_place_name(name_key):
                continue
            rows.append(
                {
                    **row,
                    "Lookup Type": "NAMA_TEMPAT",
                    "Lookup Key": name_key,
                    "Nama Tempat": name_key,
                    "source_examples": name,
                }
            )

    return pd.DataFrame(rows)


def common_or_blank(values) -> str:
    clean = sorted({clean_text(value) for value in values if clean_text(value)})
    return clean[0] if len(clean) == 1 else ""


def common_record_from_golden(candidates: pd.DataFrame, postcode: str, status: str) -> dict:
    record = {
        "Kodepos": postcode,
        "golden_candidate_count": str(len(candidates)),
        "golden_match_status": status,
    }
    for col in ["Kode Kemendagri", "Kode DATI II", "Kelurahan", "Kecamatan", "Kota/Kab", "Provinsi"]:
        record[col] = common_or_blank(candidates[col])
    return record


def exact_in_text(value: str, text: str) -> bool:
    value = norm_key(value)
    text = norm_key(text)
    return bool(value and re.search(rf"\b{re.escape(value)}\b", text))


def choose_candidate_by_osm_admin_text(candidates: pd.DataFrame, evidence_text: str) -> pd.Series | None:
    evidence_norm = norm_key(evidence_text)
    evidence_core = admin_core_key(evidence_text)

    checks = [
        ("Kelurahan_norm", evidence_norm),
        ("Kecamatan_norm", evidence_norm),
        ("Kota/Kab_core_norm", evidence_core),
        ("Provinsi_norm", evidence_norm),
    ]
    for col, evidence in checks:
        values = {value for value in candidates[col].dropna().tolist() if value}
        if len(values) <= 1:
            continue

        matched_indexes = []
        for idx, row in candidates.iterrows():
            if exact_in_text(row[col], evidence):
                matched_indexes.append(idx)
        if len(set(matched_indexes)) == 1:
            return candidates.loc[matched_indexes[0]]
    return None


def resolve_golden_with_osm_admin(
    golden_by_postcode: dict[str, pd.DataFrame],
    postcode: str,
    evidence_text: str,
) -> dict:
    postcode = clean_postcode(postcode)
    candidates = golden_by_postcode.get(postcode)
    if candidates is None or candidates.empty:
        return {
            "Kodepos": postcode,
            "Kode Kemendagri": "",
            "Kode DATI II": "",
            "Kelurahan": "",
            "Kecamatan": "",
            "Kota/Kab": "",
            "Provinsi": "",
            "golden_candidate_count": "0",
            "golden_match_status": "postcode_not_found",
        }

    if len(candidates) == 1:
        rec = candidates.iloc[0].to_dict()
        rec["golden_candidate_count"] = "1"
        rec["golden_match_status"] = "postcode_unique"
        return rec

    chosen = choose_candidate_by_osm_admin_text(candidates, evidence_text)
    if chosen is not None:
        rec = chosen.to_dict()
        rec["golden_candidate_count"] = str(len(candidates))
        rec["golden_match_status"] = "postcode_multiple_osm_admin_resolved"
        return rec

    return common_record_from_golden(candidates, postcode, "postcode_multiple")


def sum_int(values) -> int:
    total = 0
    for value in values:
        try:
            total += int(float(str(value)))
        except ValueError:
            continue
    return total


def is_resolved_status(status: str) -> bool:
    return status in {"postcode_unique", "postcode_multiple_osm_admin_resolved"}


def build_lookup_confidence(row: pd.Series) -> tuple[str, str, bool]:
    label = "Nama tempat" if row["Lookup Type"] == "NAMA_TEMPAT" else "Nama jalan"

    if row["golden_match_status"] == "postcode_not_found":
        return (
            "LOW",
            "Kodepos dari OSM belum ada di Golden, jadi belum bisa enrich wilayah.",
            False,
        )

    if int(row["lookup_candidate_count"]) == 1 and is_resolved_status(row["golden_match_status"]):
        return (
            "HIGH",
            f"{label} hanya punya satu kandidat dan wilayah bisa ditentukan dari Golden/OSM.",
            True,
        )

    if int(row["lookup_kota_count"]) == 1 and is_resolved_status(row["golden_match_status"]):
        return (
            "MEDIUM",
            f"{label} punya beberapa kodepos, tetapi masih dalam kota/kab yang sama.",
            False,
        )

    if row["golden_match_status"] == "postcode_multiple":
        return (
            "MEDIUM_LOW",
            "Kodepos punya beberapa kandidat kelurahan di Golden, perlu konteks tambahan.",
            False,
        )

    return (
        "LOW",
        f"{label} punya beberapa kandidat wilayah, perlu kota/kecamatan/kodepos tambahan.",
        False,
    )


def build_location_candidates(
    street_candidates: pd.DataFrame,
    golden_by_postcode: dict[str, pd.DataFrame],
) -> pd.DataFrame:
    source = build_location_source_rows(street_candidates)
    if source.empty:
        return pd.DataFrame(columns=LOCATION_COLUMNS)

    rows = []
    group_cols = ["Lookup Type", "Lookup Key", "Kodepos"]
    for (lookup_type, lookup_key, kodepos), group in source.groupby(group_cols, dropna=False):
        evidence_text = " | ".join(
            [
                lookup_key,
                common_or_blank(group["Jalan"]),
                common_or_blank(group["Nama Tempat"]),
                common_or_blank(group["street_raw_examples"]),
                common_or_blank(group["osm_area_queries"]),
                common_or_blank(group["osm_addr_city_examples"]),
                common_or_blank(group["osm_addr_suburb_examples"]),
                common_or_blank(group["source_examples"]),
            ]
        )
        golden = resolve_golden_with_osm_admin(golden_by_postcode, kodepos, evidence_text)
        rows.append(
            {
                "Lookup Type": lookup_type,
                "Lookup Key": lookup_key,
                "Jalan": common_or_blank(group["Jalan"]),
                "Nama Tempat": common_or_blank(group["Nama Tempat"]),
                "Kodepos": golden["Kodepos"],
                "Kode Kemendagri": golden["Kode Kemendagri"],
                "Kode DATI II": golden["Kode DATI II"],
                "Kelurahan": golden["Kelurahan"],
                "Kecamatan": golden["Kecamatan"],
                "Kota/Kab": golden["Kota/Kab"],
                "Provinsi": golden["Provinsi"],
                "golden_match_status": golden["golden_match_status"],
                "golden_candidate_count": golden["golden_candidate_count"],
                "osm_object_count": sum_int(group["osm_object_count"]),
                "street_source": common_or_blank(group["street_source"]),
                "street_raw_examples": common_or_blank(group["street_raw_examples"]),
                "osm_area_queries": common_or_blank(group["osm_area_queries"]),
                "osm_addr_city_examples": common_or_blank(group["osm_addr_city_examples"]),
                "osm_addr_suburb_examples": common_or_blank(group["osm_addr_suburb_examples"]),
                "osm_housenumber_examples": common_or_blank(group["osm_housenumber_examples"]),
                "osm_name_examples": common_or_blank(group["source_examples"]),
            }
        )

    out = pd.DataFrame(rows)
    out["lookup_candidate_count"] = out.groupby(["Lookup Type", "Lookup Key"])["Kodepos"].transform("nunique")
    out["lookup_kota_count"] = out.groupby(["Lookup Type", "Lookup Key"])["Kota/Kab"].transform(
        lambda s: s.replace("", pd.NA).dropna().nunique()
    )
    out["lookup_provinsi_count"] = out.groupby(["Lookup Type", "Lookup Key"])["Provinsi"].transform(
        lambda s: s.replace("", pd.NA).dropna().nunique()
    )

    confidence = out.apply(build_lookup_confidence, axis=1, result_type="expand")
    out["lookup_confidence"] = confidence[0]
    out["lookup_reason"] = confidence[1]
    out["safe_to_autofill_from_lookup_only"] = confidence[2]

    out_cols = LOCATION_COLUMNS + [
        "safe_to_autofill_from_lookup_only",
        "lookup_confidence",
        "lookup_reason",
        "lookup_candidate_count",
        "lookup_kota_count",
        "lookup_provinsi_count",
        "golden_match_status",
        "golden_candidate_count",
        "osm_object_count",
        "street_source",
        "street_raw_examples",
        "osm_area_queries",
        "osm_addr_city_examples",
        "osm_addr_suburb_examples",
        "osm_housenumber_examples",
        "osm_name_examples",
    ]
    return out[out_cols].sort_values(
        ["Lookup Key", "safe_to_autofill_from_lookup_only", "lookup_confidence", "Kodepos"],
        ascending=[True, False, True, True],
    )


def main() -> None:
    df = pd.read_csv(INPUT_OSM_INDEX, dtype=str).fillna("")
    golden_by_postcode = load_golden(DEFAULT_POSTCODE_MASTER)
    jalan_candidates = build_jalan_candidates(df)
    location_candidates = build_location_candidates(jalan_candidates, golden_by_postcode)

    jalan_candidates.to_csv(OUTPUT_CANDIDATES, index=False, encoding="utf-8-sig")
    location_candidates.to_csv(OUTPUT_LOCATION_CANDIDATES, index=False, encoding="utf-8-sig")

    print(f"Input street rows: {len(df)}")
    print(f"Output: {OUTPUT_CANDIDATES}")
    print()
    print("Street confidence:")
    print(jalan_candidates["street_lookup_confidence"].value_counts(dropna=False).to_string())
    print()
    print("Street safe autofill from jalan-only:")
    print(jalan_candidates["safe_to_autofill_from_jalan_only"].value_counts(dropna=False).to_string())
    print()
    print(f"Location output: {OUTPUT_LOCATION_CANDIDATES}")
    print("Lookup type:")
    print(location_candidates["Lookup Type"].value_counts(dropna=False).to_string())
    print()
    print("Lookup confidence:")
    print(location_candidates["lookup_confidence"].value_counts(dropna=False).to_string())


if __name__ == "__main__":
    main()
