from __future__ import annotations

import argparse
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd


FINAL_COLUMNS = [
    "Address Raw",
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

RUN_SAMPLE = False
DEFAULT_POSTCODE_MASTER = Path(__file__).with_name("Golden Data Postcode v2.xlsx")
DEFAULT_STREET_INDEX = Path(__file__).with_name("golden_location_candidates_from_osm.csv")
LEGACY_STREET_INDEX = Path(__file__).with_name("golden_jalan_candidates_from_osm.csv")
DEFAULT_SAMPLE_OUTPUT = Path(__file__).with_name("sample_address_output.csv")

SAMPLE_ADDRESSES = [
    "Plaza Mutiara Lantai 8, jalan Doktor Ide Anak Agung Gde Agung Kavling E.1.2 nomor 1 dan 2",
    "Kawasan Industri Tunas Bizpark Tipe C-20",
    "Jalan RS Fatmawati nomor 7",
    "Jalan Pasir kaliki No.23-25, PASKAL HYPER SQUARE Blok C.25",
    "Ceo Suite AXA Tower Lantai 45, Jl. Prof. Dr. Satrio Kav. 18",
    "GEDUNG PUSAT NIAGA PEKAN RAYA JAKARTA KEMAYORAN, JL. EKS BANDAR UDARA KEMAYORAN",
    "Gedung Plaza The Central, Jl. Ahmad Yani, No,42-A",
    "Jl. Pengangsaan Barat No.18",
    "Menara Hijau, Jalan Letjen M.T. Haryono Nomor Kavling 33",
    "Jalan Astana Anyar Gambir 10110",
    "JL JABABEKA V SFB BLOK U 30 D, KAWASAN INDUSTRI CIKARANG, DESA KARANGBARU",
    "JL.ERLANGGA, DESA GOGORANTE, KEC.NGASEM",
    "JL. TEUKU UMAR NOMOR 300 KEDATON - KOTA BANDAR LAMPUNG",
    "Jalan Abarkah",
    "Jalan Ahmad Yani",
    "Jalan Abdul Rahman Saleh",
    "Jalan Asia Afrika",
    "Jalan Teuku Umar",
    "Jalan Teuku Umar Jakarta Pusat",
    "Plaza Mutiara",
    "AXA Tower",
    "Kedutaan Besar Republik Islam Pakistan",
    "Museum Jenderal Besar Dr. A. H. Nasution",
    "Tunjungan Plaza TP 4",
    "Central Park Mall",
    "Komplek Citra Bumi Panyileukan"
]

MODEL_LABELS = {
    "ROAD",
    "RT",
    "RW",
    "POSTCODE",
    "KELURAHAN",
    "KECAMATAN",
    "KOTA_KAB",
    "PROVINSI",
    "BUILDING",
    "COMPLEX",
    "HOUSE_NO",
    "BLOCK",
    "KAVLING",
    "FLOOR",
    "KM",
}

ROAD_STOP_WORDS = {
    "NOMOR",
    "RT",
    "RW",
    "KELURAHAN",
    "KECAMATAN",
    "KABUPATEN",
    "KOTA",
    "PROVINSI",
    "BLOK",
    "KAVLING",
    "LANTAI",
    "GEDUNG",
    "MENARA",
    "TOWER",
    "PLAZA",
    "RUKO",
    "RUKAN",
    "WISMA",
    "GRAHA",
    "KAWASAN",
    "KOMPLEK",
    "KOMPLEKS",
    "PERUMAHAN",
    "PERUM",
    "UNIT",
    "TIPE",
    "KM",
    "KILOMETER",
    "LINGKUNGAN",
    "BANJAR",
    "DUSUN",
}

BUILDING_PREFIXES = {
    "GEDUNG",
    "MENARA",
    "TOWER",
    "PLAZA",
    "WISMA",
    "GRAHA",
    "RUKO",
    "RUKAN",
    "MALL",
    "APARTEMEN",
    "APARTMENT",
}

COMPLEX_PREFIXES = {
    "KAWASAN",
    "KOMPLEK",
    "KOMPLEKS",
    "PERUMAHAN",
    "PERUM",
}

BUILDING_SUFFIXES = {
    "TOWER",
    "PLAZA",
    "SQUARE",
    "CENTER",
    "CENTRE",
    "MALL",
    "RESIDENCE",
    "BUILDING",
}

COMPLEX_SUFFIXES = {"BIZPARK", "INDUSTRI", "ESTATE"}

ADMIN_TEXT_BLACKLIST = {
    "JALAN",
    "JL",
    "NOMOR",
    "NO",
    "GEDUNG",
    "MENARA",
    "TOWER",
    "PLAZA",
    "RUKO",
    "RUKAN",
    "WISMA",
    "GRAHA",
    "MALL",
    "KAWASAN",
    "KOMPLEK",
    "KOMPLEKS",
    "INDUSTRI",
    "BIZPARK",
    "SQUARE",
    "CENTER",
    "CENTRE",
    "BLOK",
    "KAVLING",
    "LANTAI",
    "LT",
    "TIPE",
    "UNIT",
    "RAYA",
    "THE",
}


@dataclass(frozen=True)
class Entity:
    start: int
    end: int
    label: str
    text: str
    source: str = "rule"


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


def phrase_set_from_norm_text(text: str) -> set[str]:
    words = text.split()
    phrases = set()
    for start in range(len(words)):
        parts = []
        for word in words[start:]:
            parts.append(word)
            phrases.add(" ".join(parts))
    return phrases


def normalize_address(raw) -> str:
    text = "" if pd.isna(raw) else str(raw)
    text = unicodedata.normalize("NFKC", text)
    text = text.replace("\r", " ").replace("\n", " ")
    text = text.upper()

    replacements = [
        (r"\bJLN?\.?\s*", "JALAN "),
        (r"\bNO(?:[,\.]|\b)\s*", "NOMOR "),
        (r"\bNMR\.?\s*", "NOMOR "),
        (r"\bNOMER\b", "NOMOR"),
        (r"\bNOMOR\s*,\s*", "NOMOR "),
        (r"\bRT\s*\.?\s*(\d{1,3})\s*/\s*(?:RW\s*\.?\s*)?(\d{1,3})\b", r"RT \1 RW \2"),
        (r"\bR\s*\.?\s*T\s*\.?\s*", "RT "),
        (r"\bR\s*\.?\s*W\s*\.?\s*", "RW "),
        (r"\bRT\s*\.?\s*", "RT "),
        (r"\bRW\s*\.?\s*", "RW "),
        (r"\bLT\s*\.?\s*", "LANTAI "),
        (r"\bLANTAI\s*\.?\s*", "LANTAI "),
        (r"\bKAV(?:LING)?\s*\.?\s*", "KAVLING "),
        (r"\bBLK\s*\.?\s*", "BLOK "),
        (r"\bBLOK\s*\.?\s*", "BLOK "),
        (r"\bKEL(?:\.|\b)\s*", "KELURAHAN "),
        (r"\bDS\s*\.?\s*", "KELURAHAN "),
        (r"\bDESA\s+", "KELURAHAN "),
        (r"\bKEC(?:\.|\b)\s*", "KECAMATAN "),
        (r"\bKAB(?:\.|\b)\s*", "KABUPATEN "),
        (r"\bKABUPATEN\s*\.?\s*", "KABUPATEN "),
        (r"\bKOTA\s*\.?\s*", "KOTA "),
        (r"\bPROV(?:\.|\b)\s*", "PROVINSI "),
        (r"\bPROP(?:\.|\b)\s*", "PROVINSI "),
        (r"\bKOMP(?:\.|\b)\s*", "KOMPLEK "),
        (r"\bKOMPLEKS\b", "KOMPLEK"),
        (r"\bGDG(?:\.|\b)\s*", "GEDUNG "),
        (r"\bGD(?:\.|\b)\s*", "GEDUNG "),
    ]
    for pattern, repl in replacements:
        text = re.sub(pattern, repl, text, flags=re.IGNORECASE)

    text = re.sub(r"\bKAVLING\s+NOMOR\s+", "KAVLING ", text)
    text = re.sub(r"[,\;\(\)\[\]\{\}]", " ", text)
    text = re.sub(r"(?<=\d)\s*-\s*(?=\d|[A-Z])", "-", text)
    text = re.sub(r"(?<=[A-Z])\s*-\s*(?=\d)", "-", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip(" .,-")


def token_spans(text: str) -> list[tuple[str, int, int]]:
    return [(m.group(0), m.start(), m.end()) for m in re.finditer(r"\S+", text)]


def has_overlap(entities: list[Entity], start: int, end: int) -> bool:
    return any(start < ent.end and end > ent.start for ent in entities)


def add_entity(entities: list[Entity], text: str, start: int, end: int, label: str, source: str = "rule") -> None:
    if start is None or end is None or start >= end:
        return
    raw_span = text[start:end]
    leading = len(raw_span) - len(raw_span.lstrip())
    trailing = len(raw_span) - len(raw_span.rstrip())
    start += leading
    end -= trailing
    if start >= end or has_overlap(entities, start, end):
        return
    entities.append(Entity(start=start, end=end, label=label, text=text[start:end], source=source))


def find_marker_span(text: str, marker_pattern: str, stop_markers: list[str], label: str, entities: list[Entity]) -> None:
    stop = "|".join(re.escape(s) for s in stop_markers)
    pattern = rf"\b(?:{marker_pattern})\b\s+[A-Z0-9][A-Z0-9 .&/'-]*?(?=\s+(?:{stop})\b|$)"
    for m in re.finditer(pattern, text):
        add_entity(entities, text, m.start(), m.end(), label)


def extract_road_entities(text: str, entities: list[Entity]) -> None:
    toks = token_spans(text)
    for i, (tok, start, _end) in enumerate(toks):
        if tok != "JALAN":
            continue
        j = i + 1
        max_j = min(len(toks), i + 12)
        while j < max_j and toks[j][0] not in ROAD_STOP_WORDS:
            if re.fullmatch(r"\d{5}", toks[j][0]):
                break
            j += 1
        stopped_by_marker = j < len(toks) and toks[j][0] in ROAD_STOP_WORDS
        if stopped_by_marker:
            while j > i + 1 and re.fullmatch(r"\d+[A-Z]?", toks[j - 1][0]):
                j -= 1
        while j > i + 1 and re.fullmatch(r"[A-Z]{1,4}\.?\d+[A-Z0-9.\-/]*", toks[j - 1][0]):
            j -= 1
        if j > i + 1:
            add_entity(entities, text, start, toks[j - 1][2], "ROAD")


def extract_prefixed_unit(text: str, entities: list[Entity], prefixes: set[str], label: str) -> None:
    toks = token_spans(text)
    hard_stops = ROAD_STOP_WORDS | {"JALAN"}
    for i, (tok, start, _end) in enumerate(toks):
        if tok not in prefixes:
            continue
        j = i + 1
        max_j = min(len(toks), i + 6)
        while j < max_j and toks[j][0] not in hard_stops:
            j += 1
        if j > i + 1:
            add_entity(entities, text, start, toks[j - 1][2], label)


def extract_suffixed_unit(text: str, entities: list[Entity], suffixes: set[str], label: str) -> None:
    toks = token_spans(text)
    for i, (tok, _start, end) in enumerate(toks):
        if tok not in suffixes:
            continue
        j = i
        while j > 0 and i - j < 4 and toks[j - 1][0] not in ROAD_STOP_WORDS and toks[j - 1][0] != "JALAN":
            j -= 1
        if j < i:
            add_entity(entities, text, toks[j][1], end, label)


def rule_based_ner(text: str) -> list[Entity]:
    entities: list[Entity] = []

    deterministic_patterns = [
        (r"\b(?:NOMOR\s+)?KAVLING\s+[A-Z0-9][A-Z0-9./&-]*", "KAVLING"),
        (r"\bBLOK\s+[A-Z0-9][A-Z0-9./&-]*", "BLOCK"),
        (r"\bLANTAI\s+[A-Z0-9][A-Z0-9./&-]*", "FLOOR"),
        (r"\b(?:KM|KILOMETER)\s+\d+(?:\.\d+)?", "KM"),
        (r"\bNOMOR\s+(?!KAVLING\b)[A-Z0-9][A-Z0-9./&-]*(?:\s+(?:DAN|&)\s+[A-Z0-9][A-Z0-9./&-]*)?", "HOUSE_NO"),
        (r"\bRT\s+\d{1,3}\b", "RT"),
        (r"\bRW\s+\d{1,3}\b", "RW"),
        (r"(?<!\d)\d{5}(?!\d)", "POSTCODE"),
    ]
    for pattern, label in deterministic_patterns:
        for m in re.finditer(pattern, text):
            add_entity(entities, text, m.start(), m.end(), label)

    marker_stops = [
        "KELURAHAN",
        "KECAMATAN",
        "KABUPATEN",
        "KOTA",
        "PROVINSI",
        "JALAN",
        "NOMOR",
        "RT",
        "RW",
        "BLOK",
        "KAVLING",
        "LANTAI",
    ]
    find_marker_span(text, "KELURAHAN", marker_stops, "KELURAHAN", entities)
    find_marker_span(text, "KECAMATAN", marker_stops, "KECAMATAN", entities)
    find_marker_span(text, "KABUPATEN|KOTA", marker_stops, "KOTA_KAB", entities)
    find_marker_span(text, "PROVINSI", marker_stops, "PROVINSI", entities)

    extract_road_entities(text, entities)
    extract_suffixed_unit(text, entities, BUILDING_SUFFIXES, "BUILDING")
    extract_suffixed_unit(text, entities, COMPLEX_SUFFIXES, "COMPLEX")
    extract_prefixed_unit(text, entities, BUILDING_PREFIXES, "BUILDING")
    extract_prefixed_unit(text, entities, COMPLEX_PREFIXES, "COMPLEX")

    return sorted(entities, key=lambda ent: (ent.start, ent.end, ent.label))


def load_spacy_model(model_path: str | None):
    if not model_path:
        return None
    try:
        import spacy
    except ImportError as exc:
        raise RuntimeError("spaCy belum terinstall. Install dengan: pip install spacy") from exc
    return spacy.load(model_path)


def model_ner(text: str, nlp) -> list[Entity]:
    if nlp is None:
        return []
    entities: list[Entity] = []
    doc = nlp(text)
    for ent in doc.ents:
        label = ent.label_.upper()
        if label in MODEL_LABELS:
            entities.append(Entity(ent.start_char, ent.end_char, label, ent.text, source="model"))
    return entities


def merge_entities(rule_entities: list[Entity], learned_entities: list[Entity]) -> list[Entity]:
    merged = list(rule_entities)
    for ent in sorted(learned_entities, key=lambda item: (item.start, item.end)):
        if not has_overlap(merged, ent.start, ent.end):
            merged.append(ent)
    return sorted(merged, key=lambda item: (item.start, item.end, item.label))


def strip_prefix(value: str, prefixes: Iterable[str]) -> str:
    out = value or ""
    for prefix in prefixes:
        out = re.sub(rf"^{re.escape(prefix)}\s+", "", out, flags=re.IGNORECASE).strip()
    return out


def values_by_label(entities: list[Entity], label: str, prefixes: Iterable[str] = ()) -> list[str]:
    values = [strip_prefix(ent.text, prefixes) for ent in entities if ent.label == label]
    return [value for value in values if value]


def first_value(entities: list[Entity], label: str, prefixes: Iterable[str] = ()) -> str:
    values = values_by_label(entities, label, prefixes)
    return values[0] if values else ""


def remove_entity_spans(text: str, entities: list[Entity], labels: set[str]) -> str:
    chars = list(text)
    for ent in entities:
        if ent.label in labels:
            for i in range(ent.start, ent.end):
                chars[i] = " "
    return re.sub(r"\s+", " ", "".join(chars)).strip()


def clean_road(road: str, matched: dict) -> str:
    road = re.sub(r"\s+", " ", road or "").strip()
    if not road:
        return ""

    area_names = [
        matched.get("kelurahan"),
        matched.get("kecamatan"),
        matched.get("kota_kab"),
        matched.get("provinsi"),
    ]
    for name in sorted([norm_key(x) for x in area_names if x], key=len, reverse=True):
        if name and norm_key(road).endswith(name):
            road = re.sub(rf"\s+{re.escape(name)}$", "", norm_key(road)).strip()
    return road


def remove_phrase(text: str, phrase: str) -> str:
    phrase = norm_key(phrase)
    if not phrase:
        return text
    return re.sub(rf"\b{re.escape(phrase)}\b", " ", text)


def remove_component_prefixes(text: str) -> str:
    text = re.sub(r"\bKELURAHAN\s+(?=\s|$)", " ", text)
    text = re.sub(r"\bKECAMATAN\s+(?=\s|$)", " ", text)
    text = re.sub(r"\bKABUPATEN\s+(?=\s|$)", " ", text)
    text = re.sub(r"\bKOTA\s+(?=\s|$)", " ", text)
    text = re.sub(r"\bPROVINSI\s+(?=\s|$)", " ", text)
    return text


def address_detail_without_admin(address_norm: str, entities: list[Entity], matched: dict) -> str:
    detail = address_norm

    for ent in entities:
        if ent.label in {"RT", "RW", "POSTCODE", "KELURAHAN", "KECAMATAN", "KOTA_KAB", "PROVINSI"}:
            detail = detail[: ent.start] + " " * (ent.end - ent.start) + detail[ent.end :]

    for field in ["kelurahan", "kecamatan", "kota_kab", "provinsi"]:
        value = matched.get(field, "")
        if field == "kota_kab":
            detail = remove_phrase(detail, admin_core_key(value))
        detail = remove_phrase(detail, value)

    detail = re.sub(r"(?<!\d)\d{5}(?!\d)", " ", detail)
    detail = remove_component_prefixes(detail)
    detail = re.sub(r"\s+", " ", detail).strip(" ,-")
    return detail


class PostcodeResolver:
    def __init__(self, master_path: str | Path, sheet_name: str = "Kode Pos"):
        self.master_path = Path(master_path)
        self.sheet_name = sheet_name
        self.df = self._load_master()
        self.by_postcode = {k: g.reset_index(drop=True) for k, g in self.df.groupby("kodepos")}
        self.text_match_values = {
            col: sorted(
                [
                    value
                    for value in self.df[col].dropna().unique().tolist()
                    if self._is_matchable_admin_name(value)
                ],
                key=len,
                reverse=True,
            )
            for col in ["provinsi_norm", "kota_kab_core_norm", "kecamatan_norm", "kelurahan_norm"]
        }
        self.text_match_value_sets = {col: set(values) for col, values in self.text_match_values.items()}

    def _load_master(self) -> pd.DataFrame:
        suffix = self.master_path.suffix.lower()
        if suffix in {".xlsx", ".xls"}:
            df = pd.read_excel(self.master_path, sheet_name=self.sheet_name, dtype=str)
        elif suffix == ".csv":
            df = pd.read_csv(self.master_path, dtype=str)
        else:
            raise ValueError("Master kodepos harus .xlsx, .xls, atau .csv")

        rename = {}
        for col in df.columns:
            key = norm_key(col)
            if key in {"KODE POS", "KODEPOS", "POSTCODE"}:
                rename[col] = "kodepos"
            elif key == "KODE KEMENDAGRI":
                rename[col] = "kode_kemendagri"
            elif key in {"KODE DATI II", "DATI II", "KODE DATI 2"}:
                rename[col] = "kode_dati_ii"
            elif key == "KELURAHAN":
                rename[col] = "kelurahan"
            elif key == "KECAMATAN":
                rename[col] = "kecamatan"
            elif key in {"KOTA KAB", "KOTA KABUPATEN", "KAB KOTA"}:
                rename[col] = "kota_kab"
            elif key == "PROVINSI":
                rename[col] = "provinsi"
        df = df.rename(columns=rename)

        required = [
            "kodepos",
            "kode_kemendagri",
            "kode_dati_ii",
            "kelurahan",
            "kecamatan",
            "kota_kab",
            "provinsi",
        ]
        missing = [col for col in required if col not in df.columns]
        if missing:
            raise ValueError(f"Kolom master kodepos belum lengkap: {missing}")

        df = df[required].fillna("").astype(str)
        df["kodepos"] = df["kodepos"].str.replace(r"\D+", "", regex=True).str.zfill(5)
        df.loc[df["kodepos"].eq("00000"), "kodepos"] = ""
        df["kode_dati_ii"] = df["kode_dati_ii"].apply(lambda x: x.zfill(4) if x.isdigit() and len(x) <= 4 else x)

        for col in ["kelurahan", "kecamatan", "kota_kab", "provinsi"]:
            df[f"{col}_norm"] = df[col].apply(norm_key)
            df[f"{col}_core_norm"] = df[col].apply(admin_core_key)
        return df[df["kodepos"].ne("")].reset_index(drop=True)

    @staticmethod
    def _exact_name_in_text(name: str, text: str) -> bool:
        name = norm_key(name)
        text = norm_key(text)
        return PostcodeResolver._normalized_name_in_text(name, text)

    @staticmethod
    def _is_matchable_admin_name(name: str) -> bool:
        if not name or name in ADMIN_TEXT_BLACKLIST:
            return False
        if " " not in name and len(name) < 5:
            return False
        return True

    @staticmethod
    def _normalized_name_in_text(name: str, text: str) -> bool:
        if not PostcodeResolver._is_matchable_admin_name(name):
            return False
        return bool(name and re.search(rf"\b{re.escape(name)}\b", text))

    def _text_filter_candidates(self, area_text: str) -> tuple[pd.DataFrame, str]:
        area_norm = norm_key(area_text)
        if not area_norm:
            return pd.DataFrame(), "no_text_match"
        area_phrases = phrase_set_from_norm_text(area_norm)
        candidates = self.df
        matched_levels = []

        for col in ["provinsi_norm", "kota_kab_core_norm", "kecamatan_norm", "kelurahan_norm"]:
            available_values = {
                value
                for value in candidates[col].dropna().unique().tolist()
                if value in self.text_match_value_sets[col]
            }
            matched = sorted(available_values & area_phrases, key=len, reverse=True)
            if matched:
                candidates = candidates[candidates[col].isin(matched)]
                matched_levels.append(col.replace("_norm", ""))

        if not matched_levels:
            return pd.DataFrame(), "no_text_match"
        return candidates.reset_index(drop=True), "text_" + "_".join(matched_levels)

    def resolve(self, address_norm: str, entities: list[Entity]) -> tuple[dict, str, int]:
        postcode = first_value(entities, "POSTCODE")
        area_text = remove_entity_spans(
            address_norm,
            entities,
            {"ROAD", "BUILDING", "COMPLEX", "HOUSE_NO", "BLOCK", "KAVLING", "FLOOR", "RT", "RW", "KM"},
        )

        if postcode:
            candidates = self.by_postcode.get(postcode)
            if candidates is None or candidates.empty:
                return {}, "no_postcode_match", 0
            return self._resolve_candidates(candidates, area_text, postcode)

        explicit_filters = {
            "kelurahan_norm": [norm_key(x) for x in values_by_label(entities, "KELURAHAN", ["KELURAHAN"])],
            "kecamatan_norm": [norm_key(x) for x in values_by_label(entities, "KECAMATAN", ["KECAMATAN"])],
            "kota_kab_core_norm": [admin_core_key(x) for x in values_by_label(entities, "KOTA_KAB", ["KOTA", "KABUPATEN"])],
            "provinsi_norm": [norm_key(x) for x in values_by_label(entities, "PROVINSI", ["PROVINSI"])],
        }
        active_filters = {k: [v for v in vals if v] for k, vals in explicit_filters.items() if any(vals)}
        if not active_filters:
            candidates, method = self._text_filter_candidates(area_text)
            if candidates.empty:
                return {}, "no_admin_evidence", 0
            return self._resolve_candidates(candidates, area_text, postcode="", method_hint=method)

        candidates = self.df
        for col, vals in active_filters.items():
            candidates = candidates[candidates[col].isin(vals)]
        if candidates.empty:
            candidates, method = self._text_filter_candidates(area_text)
            if candidates.empty:
                return {}, "admin_text_no_match", 0
            return self._resolve_candidates(candidates, area_text, postcode="", method_hint=method)
        return self._resolve_candidates(candidates.reset_index(drop=True), area_text, postcode="")

    def _resolve_candidates(
        self,
        candidates: pd.DataFrame,
        area_text: str,
        postcode: str,
        method_hint: str = "",
    ) -> tuple[dict, str, int]:
        if len(candidates) == 1:
            rec = candidates.iloc[0].to_dict()
            return self._output_record(rec, include_kelurahan=True), method_hint or "unique_match", 90 if postcode else 80

        scored = []
        area_norm = norm_key(area_text)
        for _, row in candidates.iterrows():
            score = 0
            for field, weight in [
                ("kelurahan_norm", 45),
                ("kecamatan_norm", 25),
                ("kota_kab_core_norm", 15),
                ("provinsi_norm", 10),
            ]:
                value = row[field]
                if value and re.search(rf"\b{re.escape(value)}\b", area_norm):
                    score += weight
            scored.append((score, row))
        scored.sort(key=lambda item: item[0], reverse=True)

        if scored and scored[0][0] > 0 and (len(scored) == 1 or scored[0][0] > scored[1][0]):
            return self._output_record(scored[0][1].to_dict(), include_kelurahan=True), method_hint or "scored_match", min(99, 70 + scored[0][0])

        common = {}
        for field in ["kecamatan", "kota_kab", "provinsi", "kode_dati_ii"]:
            values = {str(x) for x in candidates[field].dropna().tolist() if str(x)}
            if len(values) == 1:
                common[field] = next(iter(values))
        if postcode:
            common["kodepos"] = postcode
        return self._output_record(common, include_kelurahan=False), "ambiguous_common_fields", 55

    @staticmethod
    def _output_record(rec: dict, include_kelurahan: bool) -> dict:
        out = {
            "kodepos": rec.get("kodepos", ""),
            "kode_kemendagri": rec.get("kode_kemendagri", "") if include_kelurahan else "",
            "kode_dati_ii": rec.get("kode_dati_ii", ""),
            "kelurahan": rec.get("kelurahan", "") if include_kelurahan else "",
            "kecamatan": rec.get("kecamatan", ""),
            "kota_kab": rec.get("kota_kab", ""),
            "provinsi": rec.get("provinsi", ""),
        }
        return out


def parse_bool(value) -> bool:
    return str(value).strip().upper() in {"1", "TRUE", "T", "YES", "Y"}


def parse_int(value) -> int:
    try:
        return int(float(str(value)))
    except ValueError:
        return 0


def normalize_street_for_lookup(value) -> str:
    text = norm_key(value)
    text = re.sub(r"\bJLN?\b", "JALAN", text)
    text = re.sub(r"\bJL\b", "JALAN", text)

    tokens = text.split()
    if "JALAN" in tokens:
        text = " ".join(tokens[tokens.index("JALAN") :])

    text = re.split(
        r"\b(?:NO|NOMOR|RT|RW|KEL|KELURAHAN|DESA|KEC|KECAMATAN|KAB|KABUPATEN|KOTA|PROV|PROVINSI|BLOK|KAV|KAVLING|LANTAI|LT|UNIT|TIPE)\b",
        text,
        maxsplit=1,
    )[0]
    text = re.sub(r"\bRACHMAN\b", "RAHMAN", text)
    text = re.sub(r"\s+", " ", text).strip()
    if text and not text.startswith("JALAN "):
        text = "JALAN " + text
    return text


def normalize_name_for_lookup(value) -> str:
    text = norm_key(value)
    text = re.sub(r"\bNO\b", "NOMOR", text)
    text = re.sub(r"\bLT\b", "LANTAI", text)
    text = re.sub(r"\bKAV\b", "KAVLING", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_lookup_key(value, lookup_type: str = "") -> str:
    value_norm = norm_key(value)
    if lookup_type == "JALAN" or re.match(r"^(?:JALAN|JL|JLN)\b", value_norm):
        return normalize_street_for_lookup(value)
    return normalize_name_for_lookup(value)


def place_lookup_variants(value) -> list[str]:
    text = normalize_name_for_lookup(value)
    if not text:
        return []

    variants = [text]
    before_road = re.split(r"\bJALAN\b", text, maxsplit=1)[0].strip()
    if before_road:
        variants.append(before_road)

    trimmed = re.split(
        r"\b(?:LANTAI|NOMOR|RT|RW|KELURAHAN|DESA|KECAMATAN|KABUPATEN|KOTA|PROVINSI|BLOK|KAVLING|UNIT|TIPE)\b",
        text,
        maxsplit=1,
    )[0].strip()
    if trimmed:
        variants.append(trimmed)

    for prefix in ["GEDUNG", "MENARA", "TOWER", "PLAZA"]:
        if text.startswith(prefix + " "):
            variants.append(text[len(prefix) + 1 :].strip())

    unique = []
    seen = set()
    for variant in variants:
        variant = re.sub(r"\s+", " ", variant).strip()
        if variant and variant not in seen:
            seen.add(variant)
            unique.append(variant)
    return unique


def street_lookup_terms(address_norm: str, entities: list[Entity], road_detail: str) -> list[str]:
    terms = []

    for ent in entities:
        if ent.label == "ROAD":
            terms.append(normalize_street_for_lookup(ent.text))
        elif ent.label in {"BUILDING", "COMPLEX"}:
            terms.extend(place_lookup_variants(ent.text))

    terms.append(normalize_street_for_lookup(road_detail))
    terms.extend(place_lookup_variants(road_detail))

    if "JALAN" in address_norm:
        terms.append(normalize_street_for_lookup(address_norm))
    terms.extend(place_lookup_variants(address_norm))

    unique = []
    seen = set()
    for term in terms:
        if not term or term in seen:
            continue
        seen.add(term)
        unique.append(term)
    return unique


def merge_admin_records(primary: dict, fallback: dict) -> dict:
    merged = dict(primary or {})
    for field, value in (fallback or {}).items():
        if value and not merged.get(field):
            merged[field] = value
    return merged


def trim_road_with_street_lookup(road: str, street_matched: dict) -> str:
    if street_matched.get("_lookup_type") != "JALAN":
        return road
    lookup = street_matched.get("_lookup_norm", "")
    road_norm = norm_key(road)
    if not lookup or not road_norm.startswith("JALAN ") or not road_norm.startswith(lookup + " "):
        return road

    suffix = road_norm[len(lookup) :].strip()
    for field in ["kelurahan", "kecamatan", "kota_kab", "provinsi"]:
        value = street_matched.get(field, "")
        if field == "kota_kab":
            suffix = remove_phrase(suffix, admin_core_key(value))
        suffix = remove_phrase(suffix, value)
    suffix = re.sub(r"\s+", " ", suffix).strip(" ,-")
    return f"{lookup} {suffix}".strip() if suffix else lookup


class StreetIndexResolver:
    def __init__(self, index_path: str | Path):
        self.index_path = Path(index_path)
        self.df = self._load_index()
        self.by_lookup = {k: g.reset_index(drop=True) for k, g in self.df.groupby("lookup_norm")}

    def _load_index(self) -> pd.DataFrame:
        df = pd.read_csv(self.index_path, dtype=str).fillna("")

        rename = {}
        for col in df.columns:
            key = norm_key(col)
            if key == "LOOKUP TYPE":
                rename[col] = "lookup_type"
            elif key == "LOOKUP KEY":
                rename[col] = "lookup_key"
            elif key == "JALAN":
                rename[col] = "jalan"
            elif key in {"NAMA TEMPAT", "PLACE NAME", "NAME"}:
                rename[col] = "nama_tempat"
            elif key in {"KODE POS", "KODEPOS", "POSTCODE"}:
                rename[col] = "kodepos"
            elif key == "KODE KEMENDAGRI":
                rename[col] = "kode_kemendagri"
            elif key in {"KODE DATI II", "DATI II", "KODE DATI 2"}:
                rename[col] = "kode_dati_ii"
            elif key == "KELURAHAN":
                rename[col] = "kelurahan"
            elif key == "KECAMATAN":
                rename[col] = "kecamatan"
            elif key in {"KOTA KAB", "KOTA KABUPATEN", "KAB KOTA"}:
                rename[col] = "kota_kab"
            elif key == "PROVINSI":
                rename[col] = "provinsi"
            elif key in {"SAFE TO AUTOFILL FROM LOOKUP ONLY", "SAFE TO AUTOFILL FROM JALAN ONLY"}:
                rename[col] = "safe_to_autofill"
            elif key in {"LOOKUP CONFIDENCE", "STREET LOOKUP CONFIDENCE"}:
                rename[col] = "street_lookup_confidence"
            elif key == "GOLDEN MATCH STATUS":
                rename[col] = "golden_match_status"
            elif key in {"LOOKUP CANDIDATE COUNT", "JALAN CANDIDATE COUNT"}:
                rename[col] = "jalan_candidate_count"
            elif key == "OSM OBJECT COUNT":
                rename[col] = "osm_object_count"
        df = df.rename(columns=rename)

        if "lookup_type" not in df.columns:
            df["lookup_type"] = "JALAN"
        if "jalan" not in df.columns:
            df["jalan"] = ""
        if "nama_tempat" not in df.columns:
            df["nama_tempat"] = ""
        if "lookup_key" not in df.columns:
            df["lookup_key"] = df["jalan"]

        required = [
            "lookup_key",
            "kodepos",
            "kode_kemendagri",
            "kode_dati_ii",
            "kelurahan",
            "kecamatan",
            "kota_kab",
            "provinsi",
        ]
        missing = [col for col in required if col not in df.columns]
        if missing:
            raise ValueError(f"Kolom street index belum lengkap: {missing}")

        for col in [
            "safe_to_autofill",
            "street_lookup_confidence",
            "golden_match_status",
            "jalan_candidate_count",
            "osm_object_count",
        ]:
            if col not in df.columns:
                df[col] = ""

        df = df.fillna("").astype(str)
        df["lookup_type"] = df["lookup_type"].str.upper().str.strip()
        df["lookup_norm"] = df.apply(
            lambda row: normalize_lookup_key(row["lookup_key"], row["lookup_type"]),
            axis=1,
        )
        df["kodepos"] = df["kodepos"].str.replace(r"\D+", "", regex=True).str.zfill(5)
        df.loc[df["kodepos"].eq("00000"), "kodepos"] = ""
        df["safe_to_autofill"] = df["safe_to_autofill"].apply(parse_bool)
        df["jalan_candidate_count"] = df["jalan_candidate_count"].apply(parse_int)
        df["osm_object_count"] = df["osm_object_count"].apply(parse_int)

        for col in ["kelurahan", "kecamatan", "kota_kab", "provinsi"]:
            df[f"{col}_norm"] = df[col].apply(norm_key)
            df[f"{col}_core_norm"] = df[col].apply(admin_core_key)

        return df[df["lookup_norm"].ne("")].reset_index(drop=True)

    def _candidate_rows(self, term: str) -> tuple[pd.DataFrame, str]:
        exact = self.by_lookup.get(term)
        if exact is not None and not exact.empty:
            return exact.copy(), "exact"

        parts = term.split()
        for length in range(len(parts) - 1, 0, -1):
            prefix = " ".join(parts[:length])
            prefix_matches = self.by_lookup.get(prefix)
            if prefix_matches is not None and not prefix_matches.empty:
                return prefix_matches.copy(), "prefix"

        return pd.DataFrame(), "no_match"

    def _filter_by_context(self, candidates: pd.DataFrame, context: dict) -> pd.DataFrame:
        filtered = candidates.copy()
        for field, norm_col, norm_func in [
            ("provinsi", "provinsi_norm", norm_key),
            ("kota_kab", "kota_kab_core_norm", admin_core_key),
            ("kecamatan", "kecamatan_norm", norm_key),
            ("kelurahan", "kelurahan_norm", norm_key),
        ]:
            value = context.get(field, "")
            if not value:
                continue
            key = norm_func(value)
            available = filtered[filtered[norm_col].ne("")]
            if not available.empty and key not in set(available[norm_col]):
                return pd.DataFrame()
            narrowed = filtered[filtered[norm_col].eq(key)]
            if not narrowed.empty:
                filtered = narrowed
        return filtered.reset_index(drop=True)

    def _filter_by_address_text(self, candidates: pd.DataFrame, address_norm: str) -> pd.DataFrame:
        filtered = candidates.copy()
        address_key = norm_key(address_norm)
        address_core = admin_core_key(address_norm)
        address_phrases = phrase_set_from_norm_text(address_key)
        address_core_phrases = phrase_set_from_norm_text(address_core)
        matched_any = False

        for norm_col, text_key in [
            ("provinsi_norm", address_phrases),
            ("kota_kab_core_norm", address_core_phrases),
            ("kecamatan_norm", address_phrases),
            ("kelurahan_norm", address_phrases),
        ]:
            values = sorted(
                {value for value in filtered[norm_col].dropna().tolist() if value},
                key=len,
                reverse=True,
            )
            matched_values = [value for value in values if value in text_key]
            if matched_values:
                filtered = filtered[filtered[norm_col].isin(matched_values)]
                matched_any = True

        return filtered.reset_index(drop=True) if matched_any else candidates.reset_index(drop=True)

    def resolve(
        self,
        address_norm: str,
        entities: list[Entity],
        road_detail: str,
        admin_context: dict,
    ) -> tuple[dict, str, int]:
        best_match = {}
        best_method = "no_street_match"
        best_confidence = 0

        for term in street_lookup_terms(address_norm, entities, road_detail):
            candidates, match_type = self._candidate_rows(term)
            if candidates.empty:
                continue
            matched, method, confidence = self._resolve_candidates(candidates, address_norm, admin_context, match_type)
            if matched:
                matched = dict(matched)
                if "lookup_norm" in candidates.columns and candidates["lookup_norm"].nunique() == 1:
                    matched["_lookup_norm"] = candidates.iloc[0]["lookup_norm"]
                else:
                    matched["_lookup_norm"] = term
                if "lookup_type" in candidates.columns and candidates["lookup_type"].nunique() == 1:
                    matched["_lookup_type"] = candidates.iloc[0]["lookup_type"]
                else:
                    matched["_lookup_type"] = ""
                if confidence > best_confidence:
                    best_match = matched
                    best_method = method
                    best_confidence = confidence
                if confidence >= 82:
                    return best_match, best_method, best_confidence
        return best_match, best_method, best_confidence

    def _resolve_candidates(
        self,
        candidates: pd.DataFrame,
        address_norm: str,
        admin_context: dict,
        match_type: str,
    ) -> tuple[dict, str, int]:
        filtered = self._filter_by_context(candidates, admin_context)
        if filtered.empty:
            return {}, "street_context_conflict", 0

        filtered = self._filter_by_address_text(filtered, address_norm)
        valid = filtered[filtered["golden_match_status"].ne("postcode_not_found")].copy()
        if not valid.empty:
            filtered = valid

        if len(filtered) == 1:
            row = filtered.iloc[0].to_dict()
            if row.get("safe_to_autofill") or admin_context:
                return self._output_record(row), f"street_{match_type}_unique", 88
            if row.get("golden_match_status") == "postcode_unique":
                return self._output_record(row), f"street_{match_type}_safe", 82

        scored = []
        address_core = admin_core_key(address_norm)
        address_core_phrases = phrase_set_from_norm_text(address_core)
        for _, row in filtered.iterrows():
            score = 0
            text_evidence = 0
            for field, weight in [
                ("kelurahan_norm", 35),
                ("kecamatan_norm", 25),
                ("kota_kab_core_norm", 20),
                ("provinsi_norm", 10),
            ]:
                value = row[field]
                if value and value in address_core_phrases:
                    score += weight
                    text_evidence += weight

            if row.get("safe_to_autofill"):
                score += 30
            if row.get("golden_match_status") == "postcode_unique":
                score += 15
            if row.get("street_lookup_confidence") == "HIGH":
                score += 10
            score += min(10, int(row.get("osm_object_count", 0)))
            scored.append((score, text_evidence, row))

        scored.sort(key=lambda item: item[0], reverse=True)
        if scored:
            top_score, top_text_evidence, top_row = scored[0]
            second_score = scored[1][0] if len(scored) > 1 else -1
            if top_text_evidence > 0 and top_score >= second_score + 15:
                return self._output_record(top_row.to_dict()), f"street_{match_type}_scored", min(95, top_score)

        common = self._common_record(filtered)
        if any(common.get(field) for field in ["kodepos", "kode_dati_ii", "kelurahan", "kecamatan", "kota_kab", "provinsi"]):
            return common, f"street_{match_type}_ambiguous_common_fields", 45

        return {}, "street_ambiguous_no_common_fields", 0

    @staticmethod
    def _common_record(candidates: pd.DataFrame) -> dict:
        common = {}
        for source, target in [
            ("kodepos", "kodepos"),
            ("kode_kemendagri", "kode_kemendagri"),
            ("kode_dati_ii", "kode_dati_ii"),
            ("kelurahan", "kelurahan"),
            ("kecamatan", "kecamatan"),
            ("kota_kab", "kota_kab"),
            ("provinsi", "provinsi"),
        ]:
            values = {str(x).strip() for x in candidates[source].dropna().tolist() if str(x).strip()}
            common[target] = next(iter(values)) if len(values) == 1 else ""
        return common

    @staticmethod
    def _output_record(rec: dict) -> dict:
        return {
            "kodepos": rec.get("kodepos", ""),
            "kode_kemendagri": rec.get("kode_kemendagri", ""),
            "kode_dati_ii": rec.get("kode_dati_ii", ""),
            "kelurahan": rec.get("kelurahan", ""),
            "kecamatan": rec.get("kecamatan", ""),
            "kota_kab": rec.get("kota_kab", ""),
            "provinsi": rec.get("provinsi", ""),
        }


def read_input(path: str | Path, sheet_name=0) -> pd.DataFrame:
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(path, dtype=str)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(path, sheet_name=sheet_name, dtype=str)
    raise ValueError("Input harus .csv, .xlsx, atau .xls")


def parse_sheet_arg(value):
    if isinstance(value, str) and value.isdigit():
        return int(value)
    return value


def process_dataframe(
    df: pd.DataFrame,
    address_column: str,
    resolver: PostcodeResolver,
    nlp=None,
    street_resolver: StreetIndexResolver | None = None,
) -> pd.DataFrame:
    if address_column not in df.columns:
        raise ValueError(f"Kolom alamat '{address_column}' tidak ada. Kolom tersedia: {list(df.columns)}")

    rows = []
    for raw in df[address_column].fillna(""):
        address_raw = "" if pd.isna(raw) else str(raw)
        address_norm = normalize_address(address_raw)
        rule_entities = rule_based_ner(address_norm)
        learned_entities = model_ner(address_norm, nlp)
        entities = merge_entities(rule_entities, learned_entities)

        matched, _method, _confidence = resolver.resolve(address_norm, entities)
        road = address_detail_without_admin(address_norm, entities, matched)
        if street_resolver is not None:
            street_matched, _street_method, _street_confidence = street_resolver.resolve(
                address_norm,
                entities,
                road,
                matched,
            )
            matched = merge_admin_records(matched, street_matched)
            road = trim_road_with_street_lookup(road, street_matched)

        rows.append(
            {
                "Address Raw": address_raw,
                "Address Normalize": address_norm,
                "Jalan": road,
                "RT": first_value(entities, "RT", ["RT"]),
                "RW": first_value(entities, "RW", ["RW"]),
                "Kodepos": first_value(entities, "POSTCODE") or matched.get("kodepos", ""),
                "Kode Kemendagri": matched.get("kode_kemendagri", ""),
                "Kode DATI II": matched.get("kode_dati_ii", ""),
                "Kelurahan": matched.get("kelurahan", ""),
                "Kecamatan": matched.get("kecamatan", ""),
                "Kota/Kab": matched.get("kota_kab", ""),
                "Provinsi": matched.get("provinsi", ""),
            }
        )
    return pd.DataFrame(rows, columns=FINAL_COLUMNS)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Normalize, NER-parse, and enrich Indonesian addresses to CSV.")
    parser.add_argument("--input", required=True, help="Input .csv/.xlsx/.xls file.")
    parser.add_argument("--address-column", required=True, help="Column containing raw address text.")
    parser.add_argument("--postcode-master", required=True, help="Golden Data Postcode .xlsx/.csv file.")
    parser.add_argument("--output", required=True, help="Output CSV path.")
    parser.add_argument("--sheet", default=0, help="Input Excel sheet name/index. Ignored for CSV.")
    parser.add_argument("--postcode-sheet", default="Kode Pos", help="Postcode master sheet name for Excel.")
    parser.add_argument("--street-index", default=str(DEFAULT_STREET_INDEX), help="Optional Golden lookup CSV for jalan/place names.")
    parser.add_argument("--spacy-model", default=None, help="Optional trained spaCy NER model path/name.")
    parser.add_argument("--limit", type=int, default=None, help="Optional max rows for testing.")
    return parser


def load_street_resolver(path: str | Path | None) -> StreetIndexResolver | None:
    if not path:
        return None
    index_path = Path(path)
    if not index_path.exists() and index_path == DEFAULT_STREET_INDEX and LEGACY_STREET_INDEX.exists():
        index_path = LEGACY_STREET_INDEX
    if not index_path.exists():
        return None
    return StreetIndexResolver(index_path)


def run_sample() -> None:
    if not DEFAULT_POSTCODE_MASTER.exists():
        raise FileNotFoundError(f"Master kodepos tidak ditemukan: {DEFAULT_POSTCODE_MASTER}")

    df = pd.DataFrame({"Address": SAMPLE_ADDRESSES})
    resolver = PostcodeResolver(DEFAULT_POSTCODE_MASTER)
    street_resolver = load_street_resolver(DEFAULT_STREET_INDEX)
    result = process_dataframe(df, "Address", resolver, street_resolver=street_resolver)
    result.to_csv(DEFAULT_SAMPLE_OUTPUT, index=False, encoding="utf-8-sig")

    print(result.to_string(index=False))
    print(f"\nSaved sample CSV: {DEFAULT_SAMPLE_OUTPUT}")


def main() -> None:
    if RUN_SAMPLE:
        run_sample()
        return

    args = build_parser().parse_args()

    df = read_input(args.input, parse_sheet_arg(args.sheet))
    if args.limit is not None:
        df = df.head(args.limit).copy()

    resolver = PostcodeResolver(args.postcode_master, sheet_name=args.postcode_sheet)
    street_resolver = load_street_resolver(args.street_index)
    nlp = load_spacy_model(args.spacy_model)

    result = process_dataframe(df, args.address_column, resolver, nlp=nlp, street_resolver=street_resolver)
    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    result.to_csv(output, index=False, encoding="utf-8-sig")

    print(f"Processed rows: {len(result)}")
    print(f"Saved CSV: {output}")


if __name__ == "__main__":
    main()
