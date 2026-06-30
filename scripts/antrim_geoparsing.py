# antrim_geoparsing.py
# Extrae topónimos del texto, agrupa por día, geocodifica (Nominatim -> fallback Photon),
# y exporta Excel en la misma carpeta.
# Requisitos: spacy, geopy, pandas, openpyxl  (opcional: rapidfuzz)

import re
import json
import unicodedata
from pathlib import Path

import pandas as pd
import spacy
from geopy.geocoders import Nominatim, Photon
from geopy.exc import GeocoderTimedOut, GeocoderUnavailable
from geopy.extra.rate_limiter import RateLimiter

# -------- RUTAS --------
BASE_DIR    = Path(__file__).resolve().parent
INPUT_PATH  = BASE_DIR / "volumen_tres.txt"
OUTPUT_XLSX = BASE_DIR / "toponimos_por_dia.xlsx"
CACHE_JSON  = BASE_DIR / "geocoding_cache.json"

# -------- CONFIG --------
SPACY_MODEL = "es_core_news_md"     # si no está, cae a "es_core_news_sm"
COUNTRY_BIAS = "México"

# -------- Listas de control --------
BLACKLIST_WORDS = {r"\bantrim\b", r"\bbenajah\b", r"\bjay\b"}  # excluir como lugar
GENERIC_SINGLE = {
    "alcalde","alcaldía","prefecto","prefectura","mercado","iglesia","plaza",
    "aduana","compañía","compania","consulado","escuela","restaurante",
    "ciudadanos","vecinos","soldados","habitantes"
}
GEO_HEADS = {
    "río","rio","sierra","montaña","montañas","cerro","valle","bahía","bahia",
    "isla","islas","archipiélago","laguna","lago","golfo","puerto","cabo",
    "punta","canal","arroyo","barranca","hacienda","rancho","villa","paraje"
}
# Correcciones comunes (abreviaturas/errores OCR)
CORRECTIONS = {
    r"\bS\.?\s*L\.?\s*Potos[ií]\b": "San Luis Potosí",
    r"\bPaneuco\b": "Pánuco",
    r"\bTamosee\b": "Tamuín",
    r"\bTamowin\b": "Tamuín",
    r"\bYoucatan\b": "Yucatán",
    r"\bTamos(e|ee)\b": "Tamesí",
    r"\bFilad(el|e)fia\b": "Filadelfia",
}

# (Opcional) normalización borrosa si tienes 'rapidfuzz'
try:
    from rapidfuzz import process, fuzz
    CANONICAL_HINTS = [
        "Río Pánuco","Tamuín","Sierra Madre","Villa de Valles","San Nicolás",
        "Río Verde","Tampico","Veracruz","Mazatlán","Matamoros","Camargo",
        "San Blas","Bahama Bar","Berry Island","Filadelfia",
        "San Luis Potosí","Golfo de México"
    ]
    def fuzzy_to_canonical(s: str) -> str:
        best = process.extractOne(s, CANONICAL_HINTS, scorer=fuzz.WRatio)
        return best[0] if best and best[1] >= 90 else s
except Exception:
    def fuzzy_to_canonical(s: str) -> str:
        return s

# -------- Utilidades --------
MONTH_MAP = {
    "enero":1, "febrero":2, "marzo":3, "abril":4, "mayo":5, "junio":6,
    "julio":7, "agosto":8, "septiembre":9, "setiembre":9,
    "octubre":10, "noviembre":11, "diciembre":12
}
MONTHS_RE = "(?:" + "|".join(MONTH_MAP.keys()) + ")"

def strip_accents(s: str) -> str:
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")

def apply_corrections(text: str) -> str:
    for pat, repl in CORRECTIONS.items():
        text = re.sub(pat, repl, text, flags=re.IGNORECASE)
    return text

def normalize_place(s: str) -> str:
    s = re.sub(r"[ \t]+", " ", s.strip())
    s = re.sub(r"\s*,\s*", ", ", s)
    return s.strip(",.;: ")

def is_blacklisted(s: str) -> bool:
    low = s.lower()
    return any(re.search(pat, low) for pat in BLACKLIST_WORDS)

def is_valid_candidate(s: str) -> bool:
    if not s or len(s) < 3:
        return False
    if is_blacklisted(s):
        return False
    tokens = s.split()
    if len(tokens) == 1:
        lw = s.lower()
        if lw in GENERIC_SINGLE:
            return False
        if len(s) <= 3 and s.isalpha() and s.islower():
            return False
    return True

def looks_geo_phrase(s: str) -> bool:
    low = s.lower()
    return any(low.startswith(h + " ") or (" " + h + " ") in low for h in GEO_HEADS)

# -------- 1) Cargar + pre-limpiar texto --------
if not INPUT_PATH.exists():
    raise FileNotFoundError(f"No se encuentra el archivo: {INPUT_PATH}")
raw_text = INPUT_PATH.read_text(encoding="utf-8", errors="replace")
text = apply_corrections(raw_text)

# -------- 2) Detectar días/fechas para agrupar --------
mon_header_pat = re.compile(r'\b(' + MONTHS_RE + r')\s+de\s+(\d{4})\b', re.IGNORECASE)
headers = [{"pos": m.start(), "month": m.group(1).lower(), "year": int(m.group(2))}
           for m in mon_header_pat.finditer(text)]

day_pat = re.compile(r'\b(\d{1,2})\s+de\s+(' + MONTHS_RE + r')(?:\s+de\s+(\d{4}))?\b', re.IGNORECASE)
days = [{"pos": m.start(),
         "day": int(m.group(1)),
         "month": m.group(2).lower(),
         "year": int(m.group(3)) if m.group(3) else None}
        for m in day_pat.finditer(text)]

def assign_years_with_context(days_list, headers_list):
    events = []
    for h in headers_list: events.append(('hdr', h["pos"], h))
    for i, d in enumerate(days_list): events.append(('day', d["pos"], {"i": i}))
    events.sort(key=lambda x: x[1])
    last_year = None
    for kind, _, data in events:
        if kind == 'hdr':
            last_year = data["year"]
        else:
            i = data["i"]
            if days_list[i]["year"] is None:
                prev = [h for h in headers_list
                        if h["pos"] <= days_list[i]["pos"] and h["month"] == days_list[i]["month"]]
                if prev:
                    days_list[i]["year"] = prev[-1]["year"]
                elif last_year is not None:
                    days_list[i]["year"] = last_year
    return days_list

days = assign_years_with_context(days, headers)

day_sections = []
for idx, d in enumerate(days):
    start = d["pos"]
    end   = days[idx+1]["pos"] if idx+1 < len(days) else len(text)
    mnum  = MONTH_MAP.get(d["month"])
    if d["year"] is not None and mnum is not None:
        date_iso = f'{d["year"]:04d}-{mnum:02d}-{d["day"]:02d}'
        label    = f'{d["day"]} de {d["month"]} de {d["year"]}'
    else:
        date_iso = f'sin_fecha_{mnum:02d}-{d["day"]:02d}' if mnum else "sin_fecha"
        label    = f'{d["day"]} de {d["month"]} (año desconocido)'
    day_sections.append({"start": start, "end": end, "date_iso": date_iso, "label": label})

def date_for_offset(offset: int):
    for sec in day_sections:
        if sec["start"] <= offset < sec["end"]:
            return sec
    return None

# -------- 3) spaCy + EntityRuler --------
try:
    nlp = spacy.load(SPACY_MODEL)
except OSError:
    nlp = spacy.load("es_core_news_sm")

ruler = nlp.add_pipe("entity_ruler", before="ner") if "entity_ruler" not in nlp.pipe_names else nlp.get_pipe("entity_ruler")
patterns = [
    # Islas
    {"label": "ISLA", "pattern": [{"LOWER": {"IN": ["isla", "islas"]}}, {"LOWER": "de", "OP": "?"}, {"IS_TITLE": True, "OP": "+"}]},
    {"label": "ISLA", "pattern": [{"IS_TITLE": True, "OP": "+"}, {"LOWER": {"IN": ["island", "islands"]}}]},
    # Ríos
    {"label": "RIVER", "pattern": [{"LOWER": {"IN": ["río", "rio"]}}, {"IS_TITLE": True, "OP": "+"}]},
    # Sierras/Montañas
    {"label": "MOUNTAIN", "pattern": [{"LOWER": {"IN": ["sierra", "montaña", "montañas"]}}, {"IS_TITLE": True, "OP": "*"}]},
    # Villas/Ranchos/Haciendas
    {"label": "PLACE", "pattern": [{"LOWER": {"IN": ["villa", "rancho", "hacienda"]}}, {"LOWER": "de", "OP": "?"}, {"IS_TITLE": True, "OP": "+"}]},
    # Golfos/Bahías
    {"label": "SEA", "pattern": [{"LOWER": {"IN": ["golfo", "bahía", "bahia"]}}, {"IS_TITLE": True, "OP": "+"}]},
]
ruler.add_patterns(patterns)

doc = nlp(text)

# -------- 4) Candidatos y asignación a día --------
cands_by_day = {}  # date_iso -> [(place, label), ...]
for ent in doc.ents:
    if ent.label_ not in {"LOC","GPE","ISLA","RIVER","MOUNTAIN","PLACE","SEA"}:
        continue
    cand = normalize_place(ent.text)
    if not is_valid_candidate(cand):
        continue
    if ent.label_ not in {"GPE","LOC"} and not looks_geo_phrase(cand):
        continue
    cand = fuzzy_to_canonical(cand)
    sec = date_for_offset(ent.start_char)
    date_iso = sec["date_iso"] if sec else "sin_fecha"
    lst = cands_by_day.setdefault(date_iso, [])
    key = strip_accents(cand).lower()
    if not any(strip_accents(p).lower() == key for p, _ in lst):
        lst.append((cand, ent.label_))

# -------- 5) Geocodificadores: Nominatim + fallback Photon --------
nomi = Nominatim(user_agent="antrim_geoparsing_ua", timeout=10)
geocode_nomi = RateLimiter(
    nomi.geocode,
    min_delay_seconds=1.5,
    max_retries=3,
    error_wait_seconds=2,
    swallow_exceptions=True,
    return_value_on_exception=None,
)

photon = Photon(user_agent="antrim_geoparsing_ua", timeout=10)
geocode_photon = RateLimiter(
    photon.geocode,
    min_delay_seconds=1.0,
    max_retries=2,
    error_wait_seconds=2,
    swallow_exceptions=True,
    return_value_on_exception=None,
)

def build_query(place: str, lbl: str) -> str:
    q = place
    low = place.lower()
    if lbl == "ISLA" and not (low.startswith("isla") or low.endswith("island") or low.endswith("islands")):
        q = f"Isla {place}"
    if lbl == "RIVER" and not low.startswith(("río","rio")):
        q = f"Río {place}"
    if lbl == "MOUNTAIN" and not low.startswith(("sierra","montaña","montañas")):
        q = f"Sierra {place}"
    if "," not in q and COUNTRY_BIAS:
        q = f"{q}, {COUNTRY_BIAS}"
    return q

# preparar set global de lugares únicos
global_unique, seen_global = [], set()
for items in cands_by_day.values():
    for place, lbl in items:
        key = (strip_accents(place).lower(), lbl)
        if key not in seen_global:
            seen_global.add(key)
            global_unique.append((place, lbl))

# caché
cache = {}
if CACHE_JSON.exists():
    try:
        cache = json.loads(CACHE_JSON.read_text(encoding="utf-8"))
    except Exception:
        cache = {}

def geocode_one(place, lbl):
    q = build_query(place, lbl)
    if q in cache:
        return cache[q]

    loc, provider = None, None
    try:
        loc = geocode_nomi(q, addressdetails=True, country_codes="mx")
        provider = "nominatim_mx"
        if not loc:
            loc = geocode_nomi(q, addressdetails=True)
            provider = "nominatim_global"
    except (GeocoderTimedOut, GeocoderUnavailable, Exception):
        loc = None

    if not loc:
        try:
            loc = geocode_photon(q)  # Photon ignora addressdetails/country_codes
            provider = "photon"
        except (GeocoderTimedOut, GeocoderUnavailable, Exception):
            loc = None

    res = {
        "query": q,
        "provider": provider,
        "address": getattr(loc, "address", None),
        "lat": getattr(loc, "latitude", None),
        "lon": getattr(loc, "longitude", None),
        "raw": getattr(loc, "raw", None),
    }
    cache[q] = res
    return res

# ejecutar geocodificación (y guardar caché periódicamente)
for i, (place, lbl) in enumerate(global_unique, 1):
    geocode_one(place, lbl)
    if i % 10 == 0:
        CACHE_JSON.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
CACHE_JSON.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")

# -------- 6) Construir tabla final y exportar --------
label_map = {sec["date_iso"]: sec["label"] for sec in day_sections}
dated   = sorted([d for d in cands_by_day.keys() if not d.startswith("sin_fecha")])
undated = sorted([d for d in cands_by_day.keys() if d.startswith("sin_fecha")])
ordered_dates = dated + undated

rows = []
for date_iso in ordered_dates:
    items = cands_by_day[date_iso]
    for idx, (place, lbl) in enumerate(items, 1):
        r = geocode_one(place, lbl)
        rows.append({
            "fecha_iso": date_iso,
            "fecha": label_map.get(date_iso, "sin fecha"),
            "orden_mencion": idx,
            "tipo_detectado": lbl,
            "toponimo": place,
            "consulta_enviada": r["query"],
            "provider": r["provider"],           # proveedor usado
            "address_resuelto": r["address"],
            "lat": r["lat"],
            "lon": r["lon"],
        })

df = pd.DataFrame(rows)
df.to_excel(OUTPUT_XLSX, index=False)

print(f"\nExcel generado en: {OUTPUT_XLSX}")
print(f"Caché guardada en: {CACHE_JSON}")
print("Listo: agrupado por día, 'Antrim' excluido, islas/ríos/sierras reforzados, fallback a Photon.")
