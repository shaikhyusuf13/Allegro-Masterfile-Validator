"""
Allegro.pl Masterfile Validator
================================
A Streamlit app that loads an Allegro bulk-import masterfile (.xlsm/.xlsx),
checks whether it is ready to upload, highlights mandatory / optional / listed
attributes, and translates Polish attribute names and values into English.

The validation rules and reference data (categories, allowed values, per-category
parameters) are read directly from the supporting sheets inside the uploaded
workbook, so the app adapts to whatever categories the file contains.

Run with:  streamlit run app.py
"""

import io
import re
import unicodedata
import pandas as pd
import streamlit as st
from openpyxl import load_workbook

# ----------------------------------------------------------------------------
# Reference / translation data
# ----------------------------------------------------------------------------

# Polish -> English for attribute *keys* (normalised, ascii, no trailing type/id).
FIELD_LABELS_EN = {
    "akcja": "Action",
    "status_oferty": "Offer status",
    "id_produktu": "Product ID (EAN/UPC/ISBN/ISSN/Allegro ID)",
    "kategoria_glowna": "Main category",
    "podkategoria": "Subcategory",
    "sygnatura_sku_sprzedajacego": "Seller signature / SKU",
    "liczba_sztuk": "Quantity",
    "regula_cenowa": "Pricing rule",
    "cena": "Price",
    "cena_pl": "Price (PL)",
    "cena_cz": "Price (CZ)",
    "cena_sk": "Price (SK)",
    "cena_hu": "Price (HU)",
    "tytul_oferty": "Offer title",
    "zdjecia": "Photos",
    "opis_oferty": "Offer description",
    "cennik_dostawy": "Delivery price list",
    "czas_wysylki": "Dispatch time",
    "kraj": "Country",
    "wojewodztwo": "Province (voivodeship)",
    "kod_pocztowy": "Postal code",
    "miejscowosc": "City / town",
    "opcje_faktury": "Invoice options",
    "faktura": "Invoice",
    "przedmiot_oferty": "Offer subject (goods/service)",
    "parametry_podatkowe": "Tax parameters",
    "stawka_vat": "VAT rate",
    "vat": "VAT",
    # common category parameters
    "stan": "Condition",
    "stan_opakowania": "Packaging condition",
    "kolor": "Colour",
    "kolor_dominujacy": "Dominant colour",
    "producent": "Manufacturer",
    "kod_producenta": "Manufacturer code",
    "ean_gtin": "EAN / GTIN",
    "ean": "EAN",
    "gtin": "GTIN",
    "kod_taryfy_celnej": "Customs tariff code",
    "certyfikaty_zgodnosci": "Certificates of conformity",
    "marka": "Brand",
    "model": "Model",
    "material": "Material",
    "rozmiar": "Size",
    "waga": "Weight",
    "waga_produktu": "Product weight",
    "pojemnosc": "Capacity",
    "moc": "Power",
    "gwarancja": "Warranty",
    "wysokosc": "Height",
    "szerokosc": "Width",
    "glebokosc": "Depth",
    "dlugosc": "Length",
    "rodzaj": "Type / kind",
    "przeznaczenie": "Intended use",
    "numer_katalogowy": "Catalogue number",
    "numer_weee": "WEEE number",
    "kraj_pochodzenia": "Country of origin",
    "plec": "Gender",
    "wiek": "Age",
    "liczba_sztuk_w_opakowaniu": "Units per package",
    "typ": "Type",
    "zasilanie": "Power source",
    "uzytkowanie": "Usage",
    "zastosowanie": "Application / intended use",
    "liczba_ustawien_dlugosci_strzyzenia": "Number of cutting-length settings",
    "trymer": "Trimmer",
    "mozliwosc_mycia_pod_woda": "Washable under water",
    "czas_ladowania_min": "Charging time (min)",
    "czas_ladowania": "Charging time",
    "czas_pracy_bezprzewodowej_min": "Cordless run time (min)",
    "czas_pracy_bezprzewodowej": "Cordless run time",
    "osoba_odpowiedzialna_za_zgodnosc_produktu": "Person responsible for product compliance",
    "informacje_o_bezpieczenstwie": "Safety information",
    "warunki_zwrotow": "Return conditions",
    "warunki_reklamacji": "Complaint conditions",
    "warunki_gwarancji": "Warranty conditions",
    "kod_taryfy_celnej": "Customs tariff code",
    "seria": "Series",
    "linia": "Line / range",
    "zestaw": "Set",
    "funkcje": "Features",
    "akcesoria_w_zestawie": "Accessories included",
    "glebokosc_produktu": "Product depth",
    "szerokosc_produktu": "Product width",
    "wysokosc_produktu": "Product height",
    "dlugosc_produktu": "Product length",
    "waga_produktu": "Product weight",
    "waga_produktu_z_opakowaniem_jednostkowym": "Product weight with unit packaging",
    "srednica": "Diameter",
    "rodzaj_baterii": "Battery type",
    "typ_akumulatora": "Battery (accumulator) type",
    "zawiera_baterie": "Contains batteries",
    "zalaczone_wyposazenie": "Included equipment",
    "cechy_dodatkowe": "Additional features",
    "cechy": "Features",
    "rozdzielczosc": "Resolution",
    "napiecie": "Voltage",
    "wydajnosc": "Performance / capacity",
}

# Polish -> English for common *values*.
VALUE_TERMS_EN = {
    "nowy": "New",
    "uzywany": "Used",
    "po zwrocie": "Returned (after return)",
    "na czesci": "For parts",
    "oryginalne": "original",
    "otwarte": "opened",
    "uszkodzone": "damaged",
    "zastepcze": "replacement",
    "brak opakowania": "no packaging",
    "nie wystawiam faktury": "I do not issue an invoice",
    "faktura vat": "VAT invoice",
    "faktura vat-marza": "VAT-margin invoice",
    "faktura bez vat": "Non-VAT invoice",
    "natychmiast": "immediately",
    "towar": "goods",
    "usluga": "service",
    "polska": "Poland",
    "niemcy": "Germany",
    "tak": "yes",
    "nie": "no",
    # provinces
    "dolnoslaskie": "Lower Silesian",
    "kujawsko-pomorskie": "Kuyavian-Pomeranian",
    "lubelskie": "Lublin",
    "lubuskie": "Lubusz",
    "lodzkie": "Lodz",
    "malopolskie": "Lesser Poland",
    "mazowieckie": "Masovian",
    "opolskie": "Opole",
    "podkarpackie": "Subcarpathian",
    "podlaskie": "Podlaskie",
    "pomorskie": "Pomeranian",
    "slaskie": "Silesian",
    "swietokrzyskie": "Holy Cross",
    "warminsko-mazurskie": "Warmian-Masurian",
    "wielkopolskie": "Greater Poland",
    "zachodniopomorskie": "West Pomeranian",
}

KNOWN_SUFFIX_TYPE = {
    "dict": "list",
    "text": "text",
    "float": "decimal",
    "int": "integer",
    "integer": "integer",
    "decimal": "decimal",
    "bool": "boolean",
    "boolean": "boolean",
    "date": "date",
    "datetime": "datetime",
    "unit": "text",
}

# Base (global) fields keyed by normalised key -> rule.
# severity: "error" => blocks upload if missing; "conditional" => warning if missing
# (depends on whether the product already exists in Allegro's catalogue).
BASE_RULES = {
    "akcja":          dict(req="optional",      type="text"),
    "status_oferty":  dict(req="optional",    type="text"),
    "id_produktu":    dict(req="conditional", type="text"),
    "kategoria_glowna": dict(req="conditional", type="list", const="__categories_top"),
    "podkategoria":   dict(req="conditional", type="list"),
    "sygnatura_sku_sprzedajacego": dict(req="optional", type="text", maxlen=100),
    "liczba_sztuk":   dict(req="error", type="integer", lo=1, hi=100000),
    "regula_cenowa":  dict(req="optional", type="text"),
    "cena":           dict(req="error", type="decimal", lo=0.01, hi=1_000_000_000, dec=2),
    "cena_pl":        dict(req="error", type="decimal", lo=0.01, hi=1_000_000_000, dec=2),
    "cena_cz":        dict(req="optional", type="decimal", lo=0.01, hi=1_000_000_000, dec=2),
    "cena_sk":        dict(req="optional", type="decimal", lo=0.01, hi=1_000_000_000, dec=2),
    "cena_hu":        dict(req="optional", type="decimal", lo=0.01, hi=1_000_000_000, dec=2),
    "tytul_oferty":   dict(req="conditional", type="text", maxlen=75),
    "zdjecia":        dict(req="conditional", type="text"),
    "opis_oferty":    dict(req="optional", type="text"),
    "cennik_dostawy": dict(req="error", type="list", const="shippingRates"),
    "czas_wysylki":   dict(req="error", type="list", const="dispatchTimes"),
    "kraj":           dict(req="error", type="list", const="countries"),
    "wojewodztwo":    dict(req="conditional", type="list", const="Polska provinces"),
    "kod_pocztowy":   dict(req="conditional", type="postcode"),
    "miejscowosc":    dict(req="error", type="text"),
    "opcje_faktury":  dict(req="error", type="list", const="invoices"),
    "faktura":        dict(req="error", type="list", const="invoices"),
    "przedmiot_oferty": dict(req="optional", type="list"),
}

# The first columns are Allegro's own output columns; users leave them blank.
SYSTEM_KEYS = {
    "status", "rezultat", "id_oferty", "link_do_oferty",
    "znalezione_produkty", "walidacja",
}

# ---------------------------------------------------------------------------
# SOP compliance defaults (editable in the sidebar). These encode the company
# SOP, which goes beyond Allegro's own requirements. Values "can change per the
# EPM's suggestion", so they are defaults, not hardcoded law.
# ---------------------------------------------------------------------------
SOP_DEFAULTS = {
    "quantity": "1",                              # Liczba sztuk = 1
    "pricing_rule": "manualna",                   # Reguła Cenowa (PL)
    "shipping": "Free Shipping Allegro",          # Cennik dostawy
    "dispatch": "48h (2 dni)",                    # Czas wysyłki
    "invoice": "Faktura VAT",                     # Faktura
    "returns": "Pattern Returns Final",           # Warunki zwrotów
    "condition": "Nowy",                          # Stan
    "title_max": 75,                              # Tytuł oferty length
    "img_max": 10,                                # Zdjęcia max URLs
    "sku_prefix": "EU",                           # SKU pattern EU-<brand>-<6 digits>-FBM
    "sku_suffix": "FBM",
    "require_safety_info": True,                   # SOP: always fill safety info
    # Product ID (EAN/GTIN) check — OFF by default; user configures in the sidebar
    "pid_check": False,
    "pid_type": "EAN/GTIN",
    "pid_digits": 13,
    "pid_checkdigit": True,
}


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------

_MANUAL_ACCENTS = {"ł": "l", "Ł": "L", "ø": "o", "Ø": "O"}


def strip_accents(s: str) -> str:
    s = "".join(_MANUAL_ACCENTS.get(c, c) for c in s)
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def norm_key(s) -> str:
    """Normalise a header/key to ascii lowercase with underscores."""
    if s is None:
        return ""
    s = strip_accents(str(s)).lower().strip()
    s = re.sub(r"[\s/]+", "_", s)
    s = re.sub(r"[^\w]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s


_UNIT_TOKENS = {"kg", "g", "mg", "cm", "mm", "m", "min", "h", "ml", "l",
                "w", "v", "szt", "mah", "gb", "tb", "mb", "cale", "cali"}


def split_param_key(key: str):
    """Return (base_key_without_type/id/unit, type) for a parameter key.
    e.g. 'producent_248914_dict' -> ('producent', 'list')
         'ean_gtin_text'         -> ('ean_gtin', 'text')
         'glebokosc_produktu_cm' -> ('glebokosc_produktu', 'text')
    """
    if not key:
        return "", "text"
    parts = key.split("_")
    typ = "text"
    if parts and parts[-1] in KNOWN_SUFFIX_TYPE:
        typ = KNOWN_SUFFIX_TYPE[parts[-1]]
        parts = parts[:-1]
    # drop a trailing numeric param-id (e.g. producent_248914)
    if parts and parts[-1].isdigit():
        parts = parts[:-1]
    # drop a trailing unit token (e.g. _cm, _kg, _min)
    if len(parts) > 1 and strip_accents(parts[-1]).lower() in _UNIT_TOKENS:
        parts = parts[:-1]
    return "_".join(parts), typ


_cat_id_re = re.compile(r"\((\d+)\)\s*$")


def gtin_check_ok(digits: str) -> bool:
    """Validate a GTIN/EAN check digit (works for EAN-8/UPC-12/EAN-13/GTIN-14)."""
    if not digits.isdigit() or len(digits) < 2:
        return False
    body, check = digits[:-1], int(digits[-1])
    total = sum(int(ch) * (3 if i % 2 == 0 else 1)
                for i, ch in enumerate(reversed(body)))
    return (10 - (total % 10)) % 10 == check


def extract_cat_id(value) -> str:
    if value is None:
        return ""
    m = _cat_id_re.search(str(value))
    return m.group(1) if m else ""


# ----------------------------------------------------------------------------
# Translation
# ----------------------------------------------------------------------------

_DAYS_RE = re.compile(r"(\d+)\s*(dni|dzie[nń])", re.IGNORECASE)


def translate_label(key: str, fallback_pl: str = "") -> str:
    base, _ = split_param_key(key)
    nk = norm_key(base)
    if nk in FIELD_LABELS_EN:
        return FIELD_LABELS_EN[nk]
    nk2 = norm_key(key)
    if nk2 in FIELD_LABELS_EN:
        return FIELD_LABELS_EN[nk2]
    # handle suffixed base fields (id_produktu_ean..., regula_cenowa_pl, ...)
    mb = match_base_key(nk2) or match_base_key(nk)
    if mb and norm_key(mb) in FIELD_LABELS_EN:
        return FIELD_LABELS_EN[norm_key(mb)]
    # humanise the key
    if base:
        return base.replace("_", " ").capitalize()
    return fallback_pl or key


def clean_pl_label(s) -> str:
    """Tidy a Polish label: drop '<id>' / '[id]' artefacts and extra spaces."""
    s = re.sub(r"[<\[][^>\]]*[>\]]", "", str(s))
    return re.sub(r"\s+", " ", s).strip()


def base_offer_mandatory(base_label_map=None):
    """The standard offer-level fields Allegro red-borders on every listing.
    These are the same regardless of category and sit alongside the
    category-specific mandatory attributes. Province/postal code apply when
    shipping from Poland."""
    base_label_map = base_label_map or {}
    spec = [
        ("liczba_sztuk", "Liczba sztuk", ""),
        ("cena_pl", "Cena PL", ""),
        ("cennik_dostawy", "Cennik dostawy", ""),
        ("czas_wysylki", "Czas wysyłki", ""),
        ("kraj", "Kraj", ""),
        ("wojewodztwo", "Województwo", "if shipping from Poland"),
        ("kod_pocztowy", "Kod pocztowy", "if shipping from Poland"),
        ("miejscowosc", "Miejscowość", ""),
    ]
    rows = []
    for key, pl_default, note in spec:
        pl = base_label_map.get(key, pl_default)
        rows.append({"Attribute (PL)": pl,
                     "Attribute (EN)": translate_label(key, pl),
                     "Type": BASE_RULES.get(key, {}).get("type", "text"),
                     "Constraint": note, "Group": "Offer field", "Key": key})
    return rows


def category_attributes(ref, cat_id, label_map):
    """Return (main_category, leaf_path, mandatory_rows, optional_rows) for a category id."""
    path = ref["categories"].get(cat_id, "")
    main = path.split(">")[0].strip() if path else ""
    mandatory, optional = [], []
    for k, m in ref["params"].get(cat_id, {}).items():
        base, typ = split_param_key(k)
        pl = clean_pl_label(label_map.get(k, "")) or base.replace("_", " ").capitalize()
        en = translate_label(k, pl)
        constraint = ""
        if m.get("minlen") or m.get("maxlen"):
            lo = m.get("minlen") or 0
            hi = m.get("maxlen") or "?"
            constraint = f"{lo}-{hi} chars"
        row = {"Attribute (PL)": pl, "Attribute (EN)": en,
               "Type": typ, "Constraint": constraint,
               "Group": "Category attribute", "Key": k}
        (mandatory if m.get("required") else optional).append(row)
    mandatory.sort(key=lambda r: r["Attribute (PL)"].lower())
    optional.sort(key=lambda r: r["Attribute (PL)"].lower())
    return main, path, mandatory, optional


def translate_value(value) -> str:
    if value is None or str(value).strip() == "":
        return ""
    raw = str(value).strip()
    nv = norm_key(raw).replace("_", " ")
    if nv in VALUE_TERMS_EN:
        return VALUE_TERMS_EN[nv]
    # dispatch-time style "24h (1 dzień)" -> translate the day word
    out = _DAYS_RE.sub(lambda m: f"{m.group(1)} {'day' if m.group(1) == '1' else 'days'}", raw)
    return out if out != raw else raw


def online_translate(text: str) -> str:
    """Optional Google translation via deep-translator. Returns '' on any failure."""
    try:
        from deep_translator import GoogleTranslator
        return GoogleTranslator(source="pl", target="en").translate(text)
    except Exception:
        return ""


# ----------------------------------------------------------------------------
# Workbook parsing
# ----------------------------------------------------------------------------

def build_reference(wb):
    """Read supporting sheets into a reference dict."""
    ref = {"constants": {}, "categories": {}, "cat_top": set(),
           "params": {}, "dep_values": {}, "controlling_values": {}}

    # Constants (allowed-value lists for base fields)
    if "ConstantsSheet" in wb.sheetnames:
        for row in wb["ConstantsSheet"].iter_rows(values_only=True):
            if not row or row[0] is None:
                continue
            name = str(row[0])
            ref["constants"][name] = [str(v) for v in row[1:] if v is not None]

    # Categories: row1 paths, row2 ids, row4 top-level name
    if "CategoriesSheet" in wb.sheetnames:
        cs = wb["CategoriesSheet"]
        rows = list(cs.iter_rows(min_row=1, max_row=4, values_only=True))
        if len(rows) >= 2:
            paths, ids = rows[0], rows[1]
            for p, i in zip(paths, ids):
                if p is not None and i is not None:
                    ref["categories"][str(i)] = str(p)
        # top-level category names live in column A across all rows / row4
        for row in cs.iter_rows(values_only=True):
            if row and row[0] is not None and ">" not in str(row[0]):
                ref["cat_top"].add(str(row[0]))

    # Parameters: per (cat_id, key) -> meta
    if "ParametersSheet" in wb.sheetnames:
        for row in wb["ParametersSheet"].iter_rows(values_only=True):
            if not row or len(row) < 4 or row[1] is None or row[2] is None:
                continue
            cat_id = str(row[1])
            key = str(row[2])

            def cell(idx):
                return row[idx] if len(row) > idx else None

            required = bool(cell(5)) is True  # column F
            minlen = cell(7)
            maxlen = cell(8)
            ref["params"].setdefault(cat_id, {})[key] = dict(
                required=required,
                minlen=int(minlen) if str(minlen).isdigit() else None,
                maxlen=int(maxlen) if str(maxlen).isdigit() else None,
            )

    # Dependencies: allowed values for dict params (best effort)
    if "ParamsDependenciesSheet" in wb.sheetnames:
        for row in wb["ParamsDependenciesSheet"].iter_rows(values_only=True):
            if not row or len(row) < 4:
                continue
            cat_path = str(row[0]) if row[0] else ""
            ctrl_key = str(row[1]) if row[1] else ""
            dep_full = str(row[2]) if row[2] else ""
            ctrl_val = row[3]
            cat_id = extract_cat_id(cat_path)
            # controlling param's own allowed values = unique col-D values
            if cat_id and ctrl_key and ctrl_val is not None:
                ref["controlling_values"].setdefault((cat_id, ctrl_key), set()).add(str(ctrl_val))
            # dependent param allowed values = col H onwards (index 7+)
            dep_key = ""
            m = re.search(r"\)\s+(\S+)$", dep_full)
            if m:
                dep_key = m.group(1)
            if cat_id and dep_key:
                vals = [str(v) for v in row[7:] if v is not None] if len(row) > 7 else []
                if vals:
                    ref["dep_values"].setdefault((cat_id, dep_key), set()).update(vals)

    return ref


def _find_key_row(rows):
    """Return the index of the header/key row (containing action+category keys),
    in either Polish or English, or None."""
    for i, r in enumerate(rows[:10]):
        norm = {canonicalize(norm_key(c)) for c in r if c is not None}
        if "akcja" in norm and ("podkategoria" in norm or "kategoria_glowna" in norm
                                or any(str(k).startswith("kategoria") for k in norm)):
            return i
    return None


def parse_template(wb):
    """Locate the template sheet and its header rows, for Polish ('Szablon') or
    English ('Template') files, falling back to whichever sheet has the key row."""
    candidates = [n for n in ("Szablon", "Template") if n in wb.sheetnames]
    # also consider any sheet whose name suggests a template/szablon
    candidates += [n for n in wb.sheetnames
                   if n not in candidates
                   and ("szablon" in n.lower() or "template" in n.lower())]
    chosen, rows, key_row_idx = None, None, None
    for name in candidates:
        r = list(wb[name].iter_rows(values_only=True))
        k = _find_key_row(r)
        if k is not None:
            chosen, rows, key_row_idx = name, r, k
            break
    if chosen is None:
        # last resort: scan every sheet for a key row
        for name in wb.sheetnames:
            r = list(wb[name].iter_rows(values_only=True))
            k = _find_key_row(r)
            if k is not None:
                chosen, rows, key_row_idx = name, r, k
                break
    if chosen is None:
        chosen = "Szablon" if "Szablon" in wb.sheetnames else wb.sheetnames[0]
        rows = list(wb[chosen].iter_rows(values_only=True))
        key_row_idx = 2
    sheet_name = chosen

    keys = list(rows[key_row_idx]) if key_row_idx < len(rows) else []
    labels = list(rows[key_row_idx + 1]) if key_row_idx + 1 < len(rows) else keys
    data_start = key_row_idx + 2

    ncols = max(len(keys), len(labels))
    keys += [None] * (ncols - len(keys))
    labels += [None] * (ncols - len(labels))

    # Data rows: keep rows that have any non-empty *input* cell (col index >= 6)
    data = []
    for r in rows[data_start:]:
        r = list(r) + [None] * (ncols - len(r))
        if any(v is not None and str(v).strip() != "" for v in r[6:ncols]):
            data.append(r[:ncols])

    return sheet_name, keys[:ncols], labels[:ncols], data


def match_base_key(nk):
    """Map a normalised column key to a BASE_RULES key, allowing known prefixes
    (e.g. 'id_produktu_ean_upc...' -> 'id_produktu', 'regula_cenowa_pl' -> 'regula_cenowa')."""
    if nk in BASE_RULES:
        return nk
    for prefix in ("id_produktu", "regula_cenowa"):
        if nk.startswith(prefix):
            return prefix
    return None


# Allegro also publishes an English template whose machine keys are localised
# (action, main_category, condition_dict, ...). Map them to the canonical Polish
# keys so the same rules, SOP checks and lookups work for either language.
KEY_ALIASES = {
    "action": "akcja", "offer_status": "status_oferty",
    "main_category": "kategoria_glowna", "leaf_category": "podkategoria",
    "reference_number_seller_sku": "sygnatura_sku_sprzedajacego",
    "quantity": "liczba_sztuk",
    "pl_price": "cena_pl", "cz_price": "cena_cz", "sk_price": "cena_sk", "hu_price": "cena_hu",
    "title": "tytul_oferty", "images": "zdjecia", "offer_description": "opis_oferty",
    "shipping_price_list": "cennik_dostawy", "dispatch_time": "czas_wysylki",
    "country": "kraj", "province": "wojewodztwo", "postal_code": "kod_pocztowy",
    "city": "miejscowosc", "invoice": "opcje_faktury", "offer_subject": "przedmiot_oferty",
    "returns_terms": "warunki_zwrotow", "complaints_terms": "warunki_reklamacji",
    "producer": "producent",
    "person_responsible_for_product_compliance": "osoba_odpowiedzialna_za_zgodnosc_produktu",
    "safety_information": "informacje_o_bezpieczenstwie",
    # bare parameter bases (after split_param_key strips the _dict/_text suffix)
    "condition": "stan", "brand": "marka", "model": "model",
    "manufacturer_code": "kod_producenta", "packaging_status": "stan_opakowania",
}
_KEY_PREFIX_ALIASES = [("product_id", "id_produktu"), ("pricing_rule", "regula_cenowa")]


def canonicalize(nk):
    """Return the canonical (Polish) normalised key for an English or Polish key."""
    if nk in KEY_ALIASES:
        return KEY_ALIASES[nk]
    for pre, canon in _KEY_PREFIX_ALIASES:
        if nk.startswith(pre):
            return canon
    return nk


def classify_columns(keys, ref):
    """Return per-column metadata describing role / requirement / type."""
    cols = []
    cat_param_keys = {k for cat in ref["params"].values() for k in cat}
    for idx, key in enumerate(keys):
        nk = canonicalize(norm_key(key))
        info = dict(idx=idx, key=key, nkey=nk, role="info", req="optional",
                    type="text", const=None, base_key=None)
        base_match = match_base_key(nk)
        if key is None or nk == "":
            info["role"] = "empty"
        elif nk in SYSTEM_KEYS:
            info["role"] = "system"
        elif base_match:
            rule = BASE_RULES[base_match]
            info.update(role="base", req=rule["req"], type=rule.get("type", "text"),
                        const=rule.get("const"), base_key=base_match, rule=rule)
        elif str(key) in cat_param_keys or split_param_key(str(key))[0]:
            base, typ = split_param_key(str(key))
            info.update(role="param", type=typ, base_key=base)
        cols.append(info)
    return cols


# ----------------------------------------------------------------------------
# Validation
# ----------------------------------------------------------------------------

def _is_number(v):
    try:
        float(str(v).replace(",", "."))
        return True
    except (ValueError, TypeError):
        return False


def validate(keys, labels, data, cols, ref):
    """Return (issues, row_status). issues: list of dicts."""
    issues = []
    # locate the podkategoria / kategoria columns to resolve category per row
    sub_idx = next((c["idx"] for c in cols if c["nkey"] == "podkategoria"), None)
    id_idx = next((c["idx"] for c in cols if c.get("base_key") == "id_produktu"), None)
    kraj_idx = next((c["idx"] for c in cols if c.get("base_key") == "kraj"), None)

    row_status = []
    for rnum, row in enumerate(data):
        cat_id = extract_cat_id(row[sub_idx]) if sub_idx is not None else ""
        has_product_id = bool(id_idx is not None and row[id_idx] not in (None, "")
                              and str(row[id_idx]).strip())
        country = row[kraj_idx] if kraj_idx is not None else None
        is_pl = country is None or str(country).strip() == "" or norm_key(country) == "polska"
        row_errors = 0
        row_warnings = 0

        for c in cols:
            if c["role"] in ("system", "empty", "info"):
                continue
            val = row[c["idx"]]
            empty = val is None or str(val).strip() == ""
            sev = None
            msg = None

            # ---- requirement ----
            required = False
            req_kind = c.get("req", "optional")
            if c["role"] == "base":
                required = req_kind == "error"
                # ship-from province/postcode are mandatory when shipping from Poland
                if c["nkey"] in ("wojewodztwo", "kod_pocztowy"):
                    required = is_pl
                conditional = req_kind == "conditional" and not required
            else:  # param
                meta = ref["params"].get(cat_id, {}).get(str(c["key"]), {})
                required = meta.get("required", False)
                conditional = False

            if empty:
                if required:
                    sev, msg = "error", "Mandatory value is missing"
                elif conditional and c["role"] == "base" and not has_product_id:
                    sev, msg = "warning", "Required if the product is new (not in Allegro catalogue)"
                if sev:
                    issues.append(dict(row=rnum, col=c["idx"], key=c["key"],
                                       label=labels[c["idx"]], severity=sev, message=msg))
                    row_errors += sev == "error"
                    row_warnings += sev == "warning"
                continue  # nothing more to check on an empty cell

            # ---- type / format checks on filled cells ----
            t = c.get("type", "text")
            errs = []
            if t == "integer":
                if not _is_number(val) or float(str(val).replace(",", ".")) % 1 != 0:
                    errs.append("Should be a whole number")
            elif t == "decimal":
                if not _is_number(val):
                    errs.append("Should be a number")
                else:
                    s = str(val).replace(",", ".")
                    if "." in s and len(s.split(".")[1]) > 2:
                        errs.append("Max 2 decimal places")
            if c["role"] == "base":
                rule = c.get("rule", {})
                # price fields: must be a number greater than 0
                if c.get("base_key") in ("cena", "cena_pl", "cena_cz", "cena_sk", "cena_hu"):
                    if not _is_number(val):
                        errs.append("Price must be a number")
                    elif float(str(val).replace(",", ".")) <= 0:
                        errs.append("Price must be greater than 0")
                if _is_number(val) and ("lo" in rule or "hi" in rule):
                    num = float(str(val).replace(",", "."))
                    if "lo" in rule and num < rule["lo"] and num > 0:
                        errs.append(f"Below minimum ({rule['lo']})")
                    if "hi" in rule and num > rule["hi"]:
                        errs.append(f"Above maximum ({rule['hi']})")
                if rule.get("type") == "postcode":
                    country = None
                    kidx = next((cc["idx"] for cc in cols if cc["nkey"] == "kraj"), None)
                    if kidx is not None:
                        country = row[kidx]
                    if (country is None or norm_key(country) == "polska") and \
                            not re.fullmatch(r"\d{2}-\d{3}", str(val).strip()):
                        errs.append("Polish postal code must look like XX-XXX")
                if rule.get("maxlen") and len(str(val)) > rule["maxlen"]:
                    errs.append(f"Longer than {rule['maxlen']} characters")
            else:  # param length from ParametersSheet
                meta = ref["params"].get(cat_id, {}).get(str(c["key"]), {})
                if meta.get("maxlen") and len(str(val)) > meta["maxlen"]:
                    errs.append(f"Longer than {meta['maxlen']} characters")
                if meta.get("minlen") and len(str(val)) < meta["minlen"]:
                    errs.append(f"Shorter than {meta['minlen']} characters")

            for e in errs:
                issues.append(dict(row=rnum, col=c["idx"], key=c["key"],
                                   label=labels[c["idx"]], severity="error", message=e))
                row_errors += 1

            # ---- allowed-value membership ----
            allowed = None
            if c["role"] == "base" and c.get("const"):
                allowed = ref["constants"].get(c["const"])
            elif c["role"] == "param" and c["type"] == "list":
                a = ref["controlling_values"].get((cat_id, str(c["key"])))
                b = ref["dep_values"].get((cat_id, str(c["key"])))
                allowed = (a or set()) | (b or set()) or None
            if allowed:
                # compare case/space-insensitively, and ignore the trailing "(id: ...)"
                def clean(x):
                    return norm_key(re.sub(r"\(id:.*?\)", "", str(x)))
                if clean(val) not in {clean(a) for a in allowed}:
                    sev = "error" if c["role"] == "base" else "warning"
                    issues.append(dict(row=rnum, col=c["idx"], key=c["key"],
                                       label=labels[c["idx"]], severity=sev,
                                       message="Value is not in the list of allowed values"))
                    row_errors += sev == "error"
                    row_warnings += sev == "warning"

        row_status.append(dict(row=rnum, errors=row_errors, warnings=row_warnings,
                               category=ref["categories"].get(cat_id, row[sub_idx] if sub_idx is not None else "")))

    # ---- structural / business checks across rows ----
    def col_idx(base):
        return next((c["idx"] for c in cols if c.get("base_key") == base
                     or c["nkey"] == base), None)
    sku_idx = col_idx("sygnatura_sku_sprzedajacego")
    desc_idx = col_idx("opis_oferty")
    img_idx = col_idx("zdjecia")

    def add_issue(rnum, idx, msg, sev, key=None, label=None):
        issues.append(dict(row=rnum, col=idx if idx is not None else -1, key=key,
                           label=label, severity=sev, message=msg))
        for rs in row_status:
            if rs["row"] == rnum:
                rs["errors"] += sev == "error"
                rs["warnings"] += sev == "warning"

    def find_dups(idx):
        seen = {}
        for rnum, row in enumerate(data):
            v = row[idx] if idx is not None else None
            if v is None or str(v).strip() == "":
                continue
            seen.setdefault(str(v).strip(), []).append(rnum)
        return {v: rs for v, rs in seen.items() if len(rs) > 1}

    if sku_idx is not None:
        for v, rs in find_dups(sku_idx).items():
            for rnum in rs:
                add_issue(rnum, sku_idx, f"Duplicate SKU '{v}' (also in row(s) "
                          f"{', '.join(str(x + 1) for x in rs if x != rnum)})",
                          "warning", label="Sygnatura/SKU")
    if id_idx is not None:
        for v, rs in find_dups(id_idx).items():
            for rnum in rs:
                add_issue(rnum, id_idx, f"Duplicate product ID/EAN '{v}' (also in row(s) "
                          f"{', '.join(str(x + 1) for x in rs if x != rnum)})",
                          "warning", label="ID produktu")
    # duplicate full input rows
    seen_rows = {}
    for rnum, row in enumerate(data):
        sig = tuple(str(v).strip() for v in row[6:])
        seen_rows.setdefault(sig, []).append(rnum)
    for sig, rs in seen_rows.items():
        if len(rs) > 1:
            for rnum in rs[1:]:
                add_issue(rnum, -1, f"Duplicate of row {rs[0] + 1} "
                          "(identical product data)", "warning")
    # missing description (quality)
    if desc_idx is not None:
        for rnum, row in enumerate(data):
            if row[desc_idx] is None or str(row[desc_idx]).strip() == "":
                add_issue(rnum, desc_idx, "No offer description (recommended for quality)",
                          "warning", label="Opis oferty")

    return issues, row_status


# ----------------------------------------------------------------------------
# SOP compliance layer (company rules, on top of Allegro validation)
# ----------------------------------------------------------------------------

def _norm_val(v):
    return norm_key(re.sub(r"\(id:.*?\)", "", str(v))) if v is not None else ""


# Accept either the Polish or the English Allegro dropdown value for SOP checks,
# so the same profile works on PL ('Szablon') and EN ('Template') files.
SOP_VALUE_EQUIV = {
    "manualna": {"manualna", "manual"},
    "48h_2_dni": {"48h_2_dni", "48h_2_days"},
    "24h_1_dzien": {"24h_1_dzien", "24h_1_day"},
    "faktura_vat": {"faktura_vat", "vat_invoice", "invoice_with_vat"},
    "nowy": {"nowy", "new"},
    "uzywany": {"uzywany", "used"},
}


def _accepted_variants(expected):
    nv = _norm_val(expected)
    return SOP_VALUE_EQUIV.get(nv, {nv})


def validate_sop(keys, labels, data, cols, ref, sop):
    """Company-SOP checks. Returns a list of issue dicts with rule='SOP'.
    `sop` is a dict of expected values (see SOP_DEFAULTS)."""
    issues = []

    def cidx(*base_or_nkeys):
        for c in cols:
            if c.get("base_key") in base_or_nkeys or c["nkey"] in base_or_nkeys:
                return c["idx"]
        return None

    idx = {
        "qty": cidx("liczba_sztuk"),
        "rule": cidx("regula_cenowa"),
        "price": cidx("cena_pl", "cena"),
        "ship": cidx("cennik_dostawy"),
        "disp": cidx("czas_wysylki"),
        "inv": cidx("opcje_faktury", "faktura"),
        "ret": cidx("warunki_zwrotow"),
        "cond": cidx("stan"),
        "title": cidx("tytul_oferty"),
        "img": cidx("zdjecia"),
        "sku": cidx("sygnatura_sku_sprzedajacego"),
        "pid": cidx("id_produktu"),
        "prod": cidx("producent"),
        "resp": cidx("osoba_odpowiedzialna_za_zgodnosc_produktu"),
        "safety": cidx("informacje_o_bezpieczenstwie"),
        "cond_param": None,
    }
    def pbase(c):
        return canonicalize(norm_key(split_param_key(str(c["key"]))[0]))

    # 'stan' is usually a category attribute (stan_dict); find it among params too
    if idx["cond"] is None:
        idx["cond"] = next((c["idx"] for c in cols
                            if c["role"] == "param" and pbase(c) == "stan"), None)
    # 'producent' / brand parameter
    if idx["prod"] is None:
        idx["prod"] = next((c["idx"] for c in cols
                            if c["role"] == "param" and pbase(c) == "producent"), None)
    brand_idx = next((c["idx"] for c in cols
                      if c["role"] == "param" and pbase(c) == "marka"), None)
    safety_idx = idx["safety"]

    def add(rnum, i_idx, label, msg, sev="error"):
        issues.append(dict(row=rnum, col=i_idx if i_idx is not None else -1,
                           key=None, label=label, severity=sev, message=msg, rule="SOP"))

    def get(row, key):
        i = idx.get(key)
        return row[i] if i is not None and i < len(row) else None

    def filled(v):
        return v is not None and str(v).strip() != ""

    # which SOP fields Allegro already treats as mandatory (so we don't double-report
    # an empty cell — Allegro validation handles those)
    allegro_mand_nkeys = {c["nkey"] for c in cols
                          if c["role"] == "base" and c.get("req") == "error"}
    allegro_mand_nkeys |= {"cennik_dostawy", "czas_wysylki"}  # base 'error' ship fields

    def expect(rnum, key, expected, label, require_present=False, own_nkey=None):
        v = get(rnum_row, key)
        if filled(v):
            if _norm_val(v) not in _accepted_variants(expected):
                add(rnum, idx.get(key), label,
                    f"SOP expects '{expected}', found '{str(v).strip()}'", "error")
        elif require_present and idx.get(key) is not None \
                and (own_nkey is None or own_nkey not in allegro_mand_nkeys):
            # empty, SOP requires a value, and Allegro doesn't already flag it
            add(rnum, idx.get(key), label,
                f"SOP requires this field set to '{expected}', but it is empty", "error")

    sku_re = re.compile(rf"^{re.escape(sop['sku_prefix'])}-.+-(\d{{6}})-{re.escape(sop['sku_suffix'])}$",
                        re.IGNORECASE)

    img_seen = {}  # normalized image URL -> set of product rows that use it
    for rnum, rnum_row in enumerate(data):
        # fixed-value checks
        qv = get(rnum_row, "qty")
        if filled(qv) and str(qv).strip() not in (sop["quantity"], sop["quantity"] + ".0"):
            add(rnum, idx["qty"], "Liczba sztuk", f"SOP expects quantity {sop['quantity']}, "
                f"found '{str(qv).strip()}'", "error")
        # SOP-mandated dropdowns: must be present AND correct.
        # require_present=True flags empties for fields Allegro treats as optional
        # (invoice, pricing rule, returns); dispatch/shipping empties are already
        # caught by Allegro so they are reported there instead.
        expect(rnum, "rule", sop["pricing_rule"], "Reguła Cenowa (PL)",
               require_present=True, own_nkey="regula_cenowa")
        expect(rnum, "ship", sop["shipping"], "Cennik dostawy", own_nkey="cennik_dostawy")
        expect(rnum, "disp", sop["dispatch"], "Czas wysyłki", own_nkey="czas_wysylki")
        expect(rnum, "inv", sop["invoice"], "Opcje faktury",
               require_present=True, own_nkey="opcje_faktury")
        expect(rnum, "ret", sop["returns"], "Warunki zwrotów",
               require_present=True, own_nkey="warunki_zwrotow")
        expect(rnum, "cond", sop["condition"], "Stan")

        # price present & positive
        pv = get(rnum_row, "price")
        if filled(pv):
            try:
                if float(str(pv).replace(",", ".")) <= 0:
                    add(rnum, idx["price"], "Cena PL", "SOP: price must be greater than 0", "error")
            except ValueError:
                pass

        # title length
        tv = get(rnum_row, "title")
        if filled(tv) and len(str(tv)) > sop["title_max"]:
            add(rnum, idx["title"], "Tytuł oferty",
                f"SOP: title must be ≤ {sop['title_max']} characters (is {len(str(tv))})", "error")

        # images: 1..max, '|' separated, look like URLs
        iv = get(rnum_row, "img")
        if filled(iv):
            parts = [p.strip() for p in str(iv).split("|") if p.strip()]
            if len(parts) > sop["img_max"]:
                add(rnum, idx["img"], "Zdjęcia",
                    f"SOP: max {sop['img_max']} images, found {len(parts)}", "warning")
            bad = [p for p in parts if not re.match(r"https?://", p, re.IGNORECASE)]
            if bad:
                add(rnum, idx["img"], "Zdjęcia",
                    f"{len(bad)} image entry(ies) are not valid URLs", "warning")
            # within a product: the same image link must not appear twice (error)
            seen_here, dup_here = set(), set()
            for p in parts:
                key = p.lower()
                if key in seen_here:
                    dup_here.add(p)
                seen_here.add(key)
            if dup_here:
                add(rnum, idx["img"], "Zdjęcia",
                    f"Duplicate image link(s) within this product: "
                    f"{', '.join(sorted(dup_here))}", "error")
            # collect unique-per-product URLs for the across-products check
            for key in seen_here:
                img_seen.setdefault(key, set()).add(rnum)

        # SKU structure compliant with SOP: EU-<brand>-<6 digits>-FBM,
        # 6 digits must equal the last 6 of the EAN/UPC.
        sv = get(rnum_row, "sku")
        ean = get(rnum_row, "pid")
        ean_digits = re.sub(r"\D", "", str(ean)) if filled(ean) else ""
        if filled(sv):
            s = str(sv).strip()
            m = sku_re.match(s)
            if not m:
                add(rnum, idx["sku"], "Sygnatura/SKU",
                    f"SKU does not match SOP structure {sop['sku_prefix']}-<brand>-<6 digits>-"
                    f"{sop['sku_suffix']}", "warning")
            # cross-check the 6-digit run against the EAN even if the structure varies
            runs = re.findall(r"\d{6}", s)
            if ean_digits and runs and not any(ean_digits.endswith(r) for r in runs):
                add(rnum, idx["sku"], "Sygnatura/SKU",
                    f"SKU digits {runs} don't match last 6 of EAN '{ean_digits[-6:]}'", "error")
            elif ean_digits and not runs:
                add(rnum, idx["sku"], "Sygnatura/SKU",
                    "SKU has no 6-digit segment to match against the EAN", "warning")

        # Product ID check (optional, configured in the sidebar): confirm the
        # expected number of digits and (optionally) the GTIN check digit.
        if sop.get("pid_check") and filled(ean):
            s = str(ean).strip()
            pid_type = sop.get("pid_type", "EAN/GTIN") or "Product ID"
            want_digits = int(sop.get("pid_digits", 13))
            if s.isdigit() or ean_digits == s:  # numeric ID (skip ISBN/alphanumeric IDs)
                if len(ean_digits) != want_digits:
                    add(rnum, idx["pid"], "ID produktu",
                        f"{pid_type} should have {want_digits} digits, found {len(ean_digits)}",
                        "error")
                elif sop.get("pid_checkdigit") and not gtin_check_ok(ean_digits):
                    add(rnum, idx["pid"], "ID produktu",
                        f"{pid_type} check digit is invalid (possible typo)", "error")

        # producer / responsible person presence
        if idx["prod"] is not None and not filled(get(rnum_row, "prod")):
            add(rnum, idx["prod"], "Producent", "SOP: select a Producent (per brand)", "warning")
        if idx["resp"] is not None and not filled(get(rnum_row, "resp")):
            add(rnum, idx["resp"], "Osoba odpowiedzialna",
                "SOP: select a product-compliance person (per brand)", "warning")

        # safety info override: SOP says always fill, even though Allegro marks optional
        if sop.get("require_safety_info") and safety_idx is not None:
            sf = rnum_row[safety_idx] if safety_idx < len(rnum_row) else None
            if not filled(sf):
                add(rnum, safety_idx, "Informacje o bezpieczeństwie",
                    "SOP: always fill safety info (uploads can fail when empty). "
                    "Use the agreed Polish fallback text if none applies.", "error")

    # across products: same image link used on more than one product (warning)
    img_col = idx.get("img")
    for url, rowset in img_seen.items():
        if len(rowset) > 1:
            rs = sorted(rowset)
            for rnum in rs:
                others = ", ".join(str(x + 1) for x in rs if x != rnum)
                add(rnum, img_col, "Zdjęcia",
                    f"Image link is also used on product row(s) {others}", "warning")

    return issues

REQ_COLORS = {"error": "#c0392b", "warning": "#e67e22", "optional": "#7f8c8d"}

# scoring weights (documented in the UI/README)
W_MAND, W_ERR, W_OPT = 60, 25, 15


def compute_readiness(keys, labels, data, cols, ref, issues):
    """Per-row upload-readiness score (0-100) and status.
    Score = 100 - W_MAND*(missing mandatory / mandatory total)
                - W_ERR *(other errors, capped)
                - W_OPT *(missing optional / optional total)
    Status: >=95 Ready, 80-94 Upload with warnings, <80 Not ready.
    """
    sub_idx = next((c["idx"] for c in cols if c["nkey"] == "podkategoria"), None)
    kraj_idx = next((c["idx"] for c in cols if c.get("base_key") == "kraj"), None)
    # group issues per row
    err_by_row, missmand_by_row = {}, {}
    for i in issues:
        r = i["row"]
        if i["severity"] == "error":
            if "Mandatory value is missing" in i["message"]:
                missmand_by_row[r] = missmand_by_row.get(r, 0) + 1
            else:
                err_by_row[r] = err_by_row.get(r, 0) + 1

    out = []
    for rnum, row in enumerate(data):
        cat_id = extract_cat_id(row[sub_idx]) if sub_idx is not None else ""
        country = row[kraj_idx] if kraj_idx is not None else None
        is_pl = country is None or norm_key(country) == "polska"

        mand_total = opt_total = mand_filled = opt_filled = 0
        for c in cols:
            if c["role"] not in ("base", "param"):
                continue
            val = row[c["idx"]]
            filled = val is not None and str(val).strip() != ""
            # is this cell mandatory for THIS row?
            mandatory = False
            if c["role"] == "base":
                if c["req"] == "error":
                    mandatory = True
                elif c["req"] == "conditional" and c["nkey"] in ("wojewodztwo", "kod_pocztowy"):
                    mandatory = is_pl
                elif c["req"] == "conditional":
                    continue  # new-vs-existing product fields: don't score
            else:
                meta = ref["params"].get(cat_id, {}).get(str(c["key"]))
                if meta is None:
                    continue  # this attribute belongs to a different category — ignore
                mandatory = meta.get("required", False)
            if mandatory:
                mand_total += 1
                mand_filled += filled
            else:
                opt_total += 1
                opt_filled += filled

        missing_mand = mand_total - mand_filled
        missing_opt = opt_total - opt_filled
        other_err = err_by_row.get(rnum, 0)
        has_error = (missing_mand + other_err) > 0

        score = 100.0
        if mand_total:
            score -= W_MAND * (missing_mand / mand_total)
            score -= W_ERR * min(1.0, other_err / mand_total)
        if opt_total:
            score -= W_OPT * (missing_opt / opt_total)
        score = max(0, min(100, round(score)))

        # any blocking error (missing mandatory or a hard error) => Not ready,
        # regardless of the weighted score
        if has_error:
            status = "Not ready"
            score = min(score, 79)
        elif score >= 95:
            status = "Ready"
        else:
            status = "Upload with warnings"
        out.append(dict(row=rnum, score=score, status=status,
                        mand_total=mand_total, missing_mand=missing_mand,
                        opt_total=opt_total, missing_opt=missing_opt,
                        errors=other_err + missing_mand, category=cat_id))
    return out





def style_map(styler, func, subset=None):
    """Compatibility wrapper: pandas>=2.1 uses Styler.map, older uses applymap."""
    if hasattr(styler, "map"):
        return styler.map(func, subset=subset)
    return styler.applymap(func, subset=subset)


def make_unique(headers):
    """Append a counter to duplicate headers so pandas Styler accepts them."""
    seen, out = {}, []
    for h in headers:
        h = str(h)
        if h in seen:
            seen[h] += 1
            out.append(f"{h} ({seen[h]})")
        else:
            seen[h] = 1
            out.append(h)
    return out


def role_label(c):
    if c["role"] == "system":
        return "System / output"
    if c["role"] == "base":
        return {"error": "Mandatory", "conditional": "Conditional",
                "optional": "Optional"}.get(c["req"], "Optional") + " (base)"
    if c["role"] == "param":
        return "Category attribute"
    return "Other"


def read_csv_as_template(raw_bytes):
    """Read a CSV export into the same (keys, labels, data) shape. No supporting
    sheets, so only base-field + structural/business validation will apply."""
    import csv as _csv
    text = raw_bytes.decode("utf-8-sig", errors="replace")
    sep = ";" if text[:2000].count(";") > text[:2000].count(",") else ","
    rows = list(_csv.reader(io.StringIO(text), delimiter=sep))
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        return [], [], []
    header = rows[0]
    # pad to header width
    ncols = len(header)
    data = []
    for r in rows[1:]:
        r = list(r) + [None] * (ncols - len(r))
        data.append([(c if str(c).strip() != "" else None) for c in r[:ncols]])
    return header, header, data


def build_excel_report(issues, labels, readiness, attr_rows, translation_rows):
    """Build a multi-sheet .xlsx report in memory and return its bytes."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xl:
        # Summary
        total = len(readiness)
        ready = sum(1 for r in readiness if r["status"] == "Ready")
        warn = sum(1 for r in readiness if r["status"] == "Upload with warnings")
        fail = sum(1 for r in readiness if r["status"] == "Not ready")
        avg = round(sum(r["score"] for r in readiness) / total, 1) if total else 0
        miss = sum(r["missing_mand"] for r in readiness)
        pd.DataFrame([
            {"Metric": "Total products", "Value": total},
            {"Metric": "Ready for upload", "Value": ready},
            {"Metric": "Upload with warnings", "Value": warn},
            {"Metric": "Not ready", "Value": fail},
            {"Metric": "Missing mandatory attributes", "Value": miss},
            {"Metric": "Average readiness score", "Value": avg},
            {"Metric": "Compliance %", "Value": f"{round(100 * ready / total) if total else 0}%"},
        ]).to_excel(xl, sheet_name="Summary", index=False)
        # Readiness
        pd.DataFrame([{"Row": r["row"] + 1, "Score": r["score"], "Status": r["status"],
                       "Missing mandatory": r["missing_mand"],
                       "Missing optional": r["missing_opt"]} for r in readiness]
                     ).to_excel(xl, sheet_name="Upload readiness", index=False)
        # Validation
        vr = [{"Row": i["row"] + 1,
               "Rule": i.get("rule", "Allegro"),
               "Product ID / EAN": i.get("product_id", ""),
               "SKU": i.get("sku", ""),
               "Attribute": i.get("label") or i.get("key") or "(row)",
               "Severity": i["severity"].upper(), "Issue": i["message"]} for i in issues]
        (pd.DataFrame(vr) if vr else
         pd.DataFrame(columns=["Row", "Rule", "Product ID / EAN", "SKU", "Attribute",
                               "Severity", "Issue"])
         ).to_excel(xl, sheet_name="Validation", index=False)
        # Translation
        (pd.DataFrame(translation_rows) if translation_rows else
         pd.DataFrame(columns=["Attribute (PL)", "Attribute (EN)"])
         ).to_excel(xl, sheet_name="Translation", index=False)
        # Attributes
        (pd.DataFrame(attr_rows) if attr_rows else pd.DataFrame()
         ).to_excel(xl, sheet_name="Attributes", index=False)
    return buf.getvalue()


def main():
    st.set_page_config(page_title="Allegro Masterfile Validator", layout="wide")
    st.title("Allegro.pl Masterfile Validator")
    st.caption("Check upload-readiness, highlight mandatory / optional attributes, "
               "and translate Polish → English.")

    with st.sidebar:
        st.header("Options")
        lang = st.radio("Attribute language", ["Polish", "English", "Both"], index=2)
        use_api = st.checkbox("Use online translation for unknown terms "
                              "(needs internet, deep-translator)", value=False)
        st.divider()
        st.subheader("SOP compliance profile")
        st.caption("Company SOP rules, applied on top of Allegro validation. "
                   "Defaults follow the SOP; adjust per EPM guidance.")
        sop_on = st.checkbox("Enable SOP checks", value=True)
        sop = dict(SOP_DEFAULTS)
        if sop_on:
            sop["quantity"] = st.text_input("Quantity", SOP_DEFAULTS["quantity"])
            sop["pricing_rule"] = st.text_input("Pricing rule", SOP_DEFAULTS["pricing_rule"])
            sop["shipping"] = st.text_input("Delivery price list", SOP_DEFAULTS["shipping"])
            sop["dispatch"] = st.text_input("Dispatch time", SOP_DEFAULTS["dispatch"])
            sop["invoice"] = st.text_input("Invoice", SOP_DEFAULTS["invoice"])
            sop["returns"] = st.text_input("Return policy", SOP_DEFAULTS["returns"])
            sop["condition"] = st.text_input("Condition", SOP_DEFAULTS["condition"])
            sop["title_max"] = st.number_input("Max title length", 1, 200,
                                               SOP_DEFAULTS["title_max"])
            sop["img_max"] = st.number_input("Max images", 1, 20, SOP_DEFAULTS["img_max"])
            sop["require_safety_info"] = st.checkbox(
                "Require safety info (SOP override)", SOP_DEFAULTS["require_safety_info"])
            st.markdown("**Product ID check**")
            sop["pid_check"] = st.checkbox("Check Product ID digits", value=False,
                                           help="Off by default. Turn on to confirm the "
                                                "Product ID has an exact number of digits.")
            if sop["pid_check"]:
                sop["pid_type"] = st.text_input("Product ID type", SOP_DEFAULTS["pid_type"],
                                                help="Label used in messages, e.g. EAN, GTIN, "
                                                     "EAN/GTIN, UPC.")
                sop["pid_digits"] = st.number_input("Number of digits to confirm", 1, 20,
                                                    SOP_DEFAULTS["pid_digits"])
                sop["pid_checkdigit"] = st.checkbox("Also validate GTIN check digit", value=True)
        st.divider()
        st.markdown("**Legend**")
        st.markdown(
            f"<span style='color:{REQ_COLORS['error']}'>■</span> Mandatory&nbsp;&nbsp;"
            f"<span style='color:{REQ_COLORS['warning']}'>■</span> Conditional&nbsp;&nbsp;"
            f"<span style='color:{REQ_COLORS['optional']}'>■</span> Optional",
            unsafe_allow_html=True)

    up = st.file_uploader("Upload an Allegro masterfile (.xlsm, .xlsx) or CSV export",
                          type=["xlsm", "xlsx", "csv"])
    if not up:
        st.info("Upload a populated Allegro bulk-import file to begin. "
                "The blank template works too — it will show the attribute structure. "
                "CSV exports are supported for base-field checks (category-attribute "
                "rules need the full .xlsm).")
        return

    raw = up.read()
    is_csv = up.name.lower().endswith(".csv")

    @st.cache_data(show_spinner="Parsing file…")
    def _load(raw_bytes, csv_flag):
        if csv_flag:
            keys, labels, data = read_csv_as_template(raw_bytes)
            ref = {"constants": {}, "categories": {}, "cat_top": set(),
                   "params": {}, "dep_values": {}, "controlling_values": {}}
            return ref, "CSV", keys, labels, data
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        ref = build_reference(wb)
        sheet_name, keys, labels, data = parse_template(wb)
        return ref, sheet_name, keys, labels, data

    try:
        ref, sheet_name, keys, labels, data = _load(raw, is_csv)
    except Exception as e:
        st.error(f"Could not open the file: {e}")
        return

    cols = classify_columns(keys, ref)
    issues, row_status = validate(keys, labels, data, cols, ref)
    for i in issues:
        i.setdefault("rule", "Allegro")
    readiness = compute_readiness(keys, labels, data, cols, ref, issues)

    # ----- SOP compliance layer -----
    sop_issues = validate_sop(keys, labels, data, cols, ref, sop) if sop_on else []
    n_rows0 = len(data)
    sop_err_rows = {i["row"] for i in sop_issues if i["severity"] == "error"}
    sop_any_rows = {i["row"] for i in sop_issues}
    sop_compliant_rows = n_rows0 - len(sop_err_rows)
    sop_score = round(100 * sop_compliant_rows / n_rows0) if n_rows0 else 100
    # merge for the Issues tab / report
    all_issues = issues + sop_issues

    # attach a product identifier to every issue (for traceability in tab + report)
    _pid_idx = next((c["idx"] for c in cols if c.get("base_key") == "id_produktu"), None)
    _sku_idx = next((c["idx"] for c in cols
                     if c.get("base_key") == "sygnatura_sku_sprzedajacego"), None)
    for i in all_issues:
        r = i["row"]
        i["product_id"] = ("" if _pid_idx is None or r >= len(data) or data[r][_pid_idx] is None
                           else str(data[r][_pid_idx]))
        i["sku"] = ("" if _sku_idx is None or r >= len(data) or data[r][_sku_idx] is None
                    else str(data[r][_sku_idx]))

    # ----- header label resolution (PL / EN) -----
    def header_text(c):
        pl = labels[c["idx"]] or c["key"] or ""
        if lang == "Polish":
            return str(pl)
        en = translate_label(str(c["key"] or pl), str(pl))
        if use_api and en == str(c["key"] or pl).replace("_", " ").capitalize():
            en = online_translate(str(pl)) or en
        if lang == "English":
            return en
        return f"{pl}  /  {en}"

    input_cols = [c for c in cols if c["role"] in ("base", "param")]
    # key -> Polish label, taken from the actual template columns where available
    label_map = {str(c["key"]): labels[c["idx"]]
                 for c in cols if c["role"] == "param" and labels[c["idx"]]}
    base_label_map = {c["base_key"]: labels[c["idx"]]
                      for c in cols if c["role"] == "base" and c.get("base_key")
                      and labels[c["idx"]]}
    n_rows = len(data)
    total_err = sum(r["errors"] for r in row_status)
    total_warn = sum(r["warnings"] for r in row_status)
    rows_ok = sum(1 for r in row_status if r["errors"] == 0)
    n_ready = sum(1 for r in readiness if r["status"] == "Ready")
    n_warn = sum(1 for r in readiness if r["status"] == "Upload with warnings")
    n_fail = sum(1 for r in readiness if r["status"] == "Not ready")
    avg_score = round(sum(r["score"] for r in readiness) / n_rows, 1) if n_rows else 0
    missing_attr_total = sum(r["missing_mand"] for r in readiness)
    compliance_pct = round(100 * n_ready / n_rows) if n_rows else 0

    # ----- verdict banner -----
    if n_rows == 0:
        st.warning("No data rows found — this looks like a blank template. "
                   "The attribute structure is shown below.")
    elif total_err == 0:
        st.success(f"✅ Good to upload — {n_rows} offer row(s), no blocking errors."
                   + (f" ({total_warn} warning(s) to review.)" if total_warn else ""))
    else:
        st.error(f"❌ Not ready to upload — {total_err} error(s) across "
                 f"{n_rows - rows_ok} of {n_rows} row(s). {total_warn} warning(s).")

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("Products", n_rows)
    c2.metric("Ready", n_ready)
    c3.metric("Warnings", n_warn)
    c4.metric("Not ready", n_fail)
    c5.metric("Allegro readiness", f"{compliance_pct}%")
    c6.metric("SOP compliance", f"{sop_score}%" if sop_on else "—")

    # ----- downloadable Excel compliance report -----
    if n_rows:
        attr_rows_for_report = [{
            "Attribute (PL)": str(labels[c["idx"]] or c["key"] or ""),
            "Attribute (EN)": translate_label(str(c["key"] or labels[c["idx"]] or ""),
                                              str(labels[c["idx"]] or "")),
            "Requirement": role_label(c), "Type": c["type"],
        } for c in input_cols]
        translation_rows = [{"Attribute (PL)": a["Attribute (PL)"],
                             "Attribute (EN)": a["Attribute (EN)"]}
                            for a in attr_rows_for_report]
        try:
            report = build_excel_report(all_issues, labels, readiness,
                                        attr_rows_for_report, translation_rows)
            st.download_button("⬇ Download full compliance report (Excel)", report,
                               "allegro_compliance_report.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:
            st.caption(f"(Excel report unavailable: {e})")

    tab_dash, tab_cat, tab_overview, tab_data, tab_issues = st.tabs(
        ["Dashboard", "Category explorer", "Attributes", "Data + highlights", "Issues"])

    # ---------- Dashboard ----------
    with tab_dash:
        if n_rows == 0:
            st.info("Upload a populated file to see the compliance dashboard.")
        else:
            d1, d2, d3, d4 = st.columns(4)
            d1.metric("Average readiness score", f"{avg_score}")
            d2.metric("Missing mandatory attrs", missing_attr_total)
            d3.metric("Total Allegro errors", total_err)
            d4.metric("SOP compliance", f"{sop_score}%" if sop_on else "—")
            if sop_on:
                sop_err = sum(1 for i in sop_issues if i["severity"] == "error")
                sop_warn = sum(1 for i in sop_issues if i["severity"] == "warning")
                st.caption(f"SOP layer: {len(sop_err_rows)} of {n_rows} product(s) have an "
                           f"SOP error · {sop_err} SOP error(s), {sop_warn} SOP warning(s) total.")
            st.markdown("**Upload-readiness status**")
            status_df = pd.DataFrame(
                {"Products": [n_ready, n_warn, n_fail]},
                index=["Ready", "Upload with warnings", "Not ready"])
            st.bar_chart(status_df, height=240)

            # top missing mandatory attributes across all rows
            from collections import Counter
            miss_counter = Counter()
            for i in issues:
                if i["severity"] == "error" and "Mandatory value is missing" in i["message"]:
                    miss_counter[str(i.get("label") or i.get("key"))] += 1
            if miss_counter:
                st.markdown("**Most frequently missing mandatory attributes**")
                top = miss_counter.most_common(12)
                miss_df = pd.DataFrame({"Missing in N rows": [c for _, c in top]},
                                       index=[k for k, _ in top])
                st.bar_chart(miss_df, height=300)
            else:
                st.caption("No missing mandatory attributes across the file. 🎉")

            st.markdown("**Per-product readiness**")
            _pid_i = next((c["idx"] for c in cols if c.get("base_key") == "id_produktu"), None)
            _sku_i = next((c["idx"] for c in cols
                           if c.get("base_key") == "sygnatura_sku_sprzedajacego"), None)

            def _cv(ri, idx_):
                if idx_ is None or ri >= len(data) or data[ri][idx_] is None:
                    return ""
                return str(data[ri][idx_])

            rd = pd.DataFrame([{"Row": r["row"] + 1,
                                "Product ID / EAN": _cv(r["row"], _pid_i),
                                "SKU": _cv(r["row"], _sku_i),
                                "Score": r["score"],
                                "Status": r["status"],
                                "Missing mandatory": r["missing_mand"],
                                "Category": ref["categories"].get(r["category"], r["category"])}
                               for r in readiness])

            def color_status(v):
                return {"Ready": "color:#1e8449;font-weight:600",
                        "Upload with warnings": f"color:{REQ_COLORS['warning']}",
                        "Not ready": f"color:{REQ_COLORS['error']};font-weight:600"}.get(v, "")
            st.dataframe(style_map(rd.style, color_status, subset=["Status"]),
                         use_container_width=True, hide_index=True, height=360)

    # ---------- Category explorer ----------
    with tab_cat:
        st.subheader("Browse a category's mandatory & optional attributes")
        # build main -> [(cat_id, leaf_name, path)]
        tree = {}
        for cid, path in ref["categories"].items():
            if not ref["params"].get(cid):
                continue  # only categories that actually carry attributes
            main = path.split(">")[0].strip()
            leaf = re.sub(r"\s*\(\d+\)\s*$", "", path.split(">")[-1].strip())
            tree.setdefault(main, []).append((cid, leaf, path))
        if not tree:
            st.info("This file does not contain per-category attribute definitions "
                    "(CSV uploads and some exports omit them).")
        else:
            mains = sorted(tree.keys())
            cm, cl = st.columns(2)
            main_sel = cm.selectbox("Main category", mains)
            leaves = sorted(tree[main_sel], key=lambda x: x[1].lower())
            leaf_labels = [f"{lf}  ({cid})" for cid, lf, _ in leaves]
            leaf_idx = cl.selectbox("Leaf (sub)category", range(len(leaves)),
                                    format_func=lambda i: leaf_labels[i])
            cid_sel = leaves[leaf_idx][0]

            main_cat, full_path, cat_mand, opt = category_attributes(ref, cid_sel, label_map)
            base_mand = base_offer_mandatory(base_label_map)
            mand = base_mand + cat_mand  # full red-bordered set = offer fields + category attrs
            st.markdown(f"**Main category:** {main_cat}  \n"
                        f"**Leaf category:** {full_path}  \n"
                        f"**Category ID:** {cid_sel}")
            st.caption(f"Mandatory total: {len(mand)} "
                       f"({len(base_mand)} standard offer fields + {len(cat_mand)} "
                       f"category attributes). These are the cells Allegro marks with a "
                       f"red border. Province / postal code apply when shipping from Poland.")

            cols_order = ["Group", "Attribute (PL)", "Attribute (EN)", "Type", "Constraint"]
            mcol, ocol = st.columns(2)
            with mcol:
                st.markdown(f"<span style='color:{REQ_COLORS['error']};font-weight:600'>"
                            f"● Mandatory ({len(mand)})</span>",
                            unsafe_allow_html=True)
                if mand:
                    st.dataframe(pd.DataFrame(mand)[cols_order],
                                 use_container_width=True, hide_index=True, height=460)
                else:
                    st.caption("No mandatory attributes for this category.")
            with ocol:
                st.markdown(f"<span style='color:{REQ_COLORS['optional']};font-weight:600'>"
                            f"● Optional ({len(opt)})</span>",
                            unsafe_allow_html=True)
                if opt:
                    st.dataframe(pd.DataFrame(opt)[["Attribute (PL)", "Attribute (EN)",
                                                    "Type", "Constraint"]],
                                 use_container_width=True, hide_index=True, height=460)
                else:
                    st.caption("No optional attributes for this category.")

            all_rows = ([{**r, "Requirement": "Mandatory"} for r in mand] +
                        [{**r, "Requirement": "Optional", "Group": "Category attribute"}
                         for r in opt])
            st.download_button(
                "Download this category's attributes (CSV)",
                pd.DataFrame(all_rows).to_csv(index=False).encode("utf-8"),
                f"category_{cid_sel}_attributes.csv", "text/csv")

    # ---------- Attributes overview ----------
    with tab_overview:
        st.subheader("Listed attributes")
        if not input_cols:
            st.warning("No recognizable attribute columns were found in this file. "
                       "If this is an Allegro export, make sure it contains the "
                       "'Template'/'Szablon' sheet with the header rows.")
        rows = []
        cat_ids_present = {extract_cat_id(data[r][next((c['idx'] for c in cols if c['nkey']=='podkategoria'), 0)])
                           for r in range(n_rows)} if n_rows else set()
        for c in input_cols:
            pl = labels[c["idx"]] or c["key"] or ""
            req = role_label(c)
            # refine param requirement using categories present in the file
            if c["role"] == "param":
                reqd = any(ref["params"].get(cid, {}).get(str(c["key"]), {}).get("required")
                           for cid in cat_ids_present) if cat_ids_present else None
                req = "Category attribute — mandatory" if reqd else \
                      ("Category attribute — optional" if reqd is False else "Category attribute")
            rows.append({
                "Attribute (PL)": str(pl),
                "Attribute (EN)": translate_label(str(c["key"] or pl), str(pl)),
                "Key": c["key"],
                "Type": c["type"],
                "Requirement": req,
            })
        df_attr = pd.DataFrame(rows)

        def color_req(v):
            if "Mandatory" in v or "mandatory" in v:
                return f"color:{REQ_COLORS['error']};font-weight:600"
            if "Conditional" in v:
                return f"color:{REQ_COLORS['warning']}"
            if "System" in v:
                return "color:#95a5a6;font-style:italic"
            return f"color:{REQ_COLORS['optional']}"

        if not df_attr.empty:
            st.dataframe(style_map(df_attr.style, color_req, subset=["Requirement"]),
                         use_container_width=True, height=460)
            st.download_button("Download attribute list (CSV)",
                               df_attr.to_csv(index=False).encode("utf-8"),
                               "allegro_attributes.csv", "text/csv")

    # ---------- Data + highlights ----------
    with tab_data:
        if n_rows == 0:
            st.info("No data rows to display.")
        else:
            show_cols = [c for c in cols if c["role"] in ("base", "param")]
            headers = make_unique([header_text(c) for c in show_cols])
            # build display frame
            table = []
            for r in range(n_rows):
                table.append([("" if data[r][c["idx"]] is None else data[r][c["idx"]])
                              for c in show_cols])
            df = pd.DataFrame(table, columns=headers)

            # cell highlighting via a parallel style matrix
            issue_cells = {(i["row"], i["col"]): i["severity"] for i in issues}
            col_idx_map = [c["idx"] for c in show_cols]
            sub_idx = next((c["idx"] for c in cols if c["nkey"] == "podkategoria"), None)
            kraj_idx = next((c["idx"] for c in cols if c.get("base_key") == "kraj"), None)

            def is_mandatory_cell(ri, c):
                cat_id = extract_cat_id(data[ri][sub_idx]) if sub_idx is not None else ""
                if c["role"] == "base":
                    if c["req"] == "error":
                        return True
                    if c["req"] == "conditional" and c["nkey"] in ("wojewodztwo", "kod_pocztowy"):
                        country = data[ri][kraj_idx] if kraj_idx is not None else None
                        return country is None or norm_key(country) == "polska"
                    return False
                return ref["params"].get(cat_id, {}).get(str(c["key"]), {}).get("required", False)

            # 4-colour scheme: red error, yellow warning, green compliant mandatory, plain otherwise
            def apply_styles(d):
                out = pd.DataFrame("", index=d.index, columns=d.columns)
                for ri in range(len(d)):
                    for pos, c in enumerate(show_cols):
                        sev = issue_cells.get((ri, c["idx"]))
                        if sev == "error":
                            out.iloc[ri, pos] = "background-color:#f7c1c1"
                        elif sev == "warning":
                            out.iloc[ri, pos] = "background-color:#fac775"
                        else:
                            val = data[ri][c["idx"]]
                            filled = val is not None and str(val).strip() != ""
                            if filled and is_mandatory_cell(ri, c):
                                out.iloc[ri, pos] = "background-color:#c0dd97"
                return out

            # header colouring by requirement
            def header_styles():
                styles = []
                for pos, c in enumerate(show_cols):
                    if c["role"] == "base" and c["req"] == "error":
                        col = REQ_COLORS["error"]
                    elif c["role"] == "base" and c["req"] == "conditional":
                        col = REQ_COLORS["warning"]
                    elif c["role"] == "param":
                        col = "#2c3e50"
                    else:
                        col = REQ_COLORS["optional"]
                    styles.append({"selector": f"th.col_heading.col{pos}",
                                   "props": [("color", col), ("font-weight", "600")]})
                return styles

            styler = df.style.apply(apply_styles, axis=None).set_table_styles(header_styles())
            st.markdown("<span style='background:#f7c1c1'>&nbsp;red&nbsp;</span> error&nbsp;&nbsp;"
                        "<span style='background:#fac775'>&nbsp;yellow&nbsp;</span> warning / missing optional&nbsp;&nbsp;"
                        "<span style='background:#c0dd97'>&nbsp;green&nbsp;</span> compliant mandatory&nbsp;&nbsp;"
                        "— header colour shows requirement level.", unsafe_allow_html=True)
            st.dataframe(styler, use_container_width=True, height=460)

    # ---------- Issues ----------
    with tab_issues:
        if not all_issues:
            st.success("No issues found (Allegro + SOP).")
        else:
            rule_filter = st.radio("Show", ["All", "Allegro only", "SOP only"],
                                   horizontal=True, index=0)
            shown = all_issues
            if rule_filter == "Allegro only":
                shown = [i for i in all_issues if i.get("rule") != "SOP"]
            elif rule_filter == "SOP only":
                shown = [i for i in all_issues if i.get("rule") == "SOP"]

            title_idx = next((c["idx"] for c in cols if c.get("base_key") == "tytul_oferty"), None)
            status_by_row = {r["row"]: r["status"] for r in readiness}

            def cell_val(ridx, idx_):
                if idx_ is None or ridx >= len(data):
                    return ""
                v = data[ridx][idx_]
                return "" if v is None else str(v)

            # ----- per-product summary (one row per product) -----
            from collections import defaultdict
            by_row = defaultdict(list)
            for i in shown:
                by_row[i["row"]].append(i)

            st.markdown("**Issues by product**")
            summary = []
            for rnum in sorted(by_row):
                grp = by_row[rnum]
                ne = sum(1 for i in grp if i["severity"] == "error")
                nw = sum(1 for i in grp if i["severity"] == "warning")
                attrs = ", ".join(dict.fromkeys(  # unique, order-preserving
                    str(i["label"] or i["key"]) for i in grp))
                summary.append({
                    "Row": rnum + 1,
                    "Product ID / EAN": grp[0].get("product_id", ""),
                    "SKU": grp[0].get("sku", ""),
                    "Title": cell_val(rnum, title_idx),
                    "Status": status_by_row.get(rnum, ""),
                    "Errors": ne,
                    "Warnings": nw,
                    "Attributes with issues": attrs,
                })
            df_sum = pd.DataFrame(summary)

            def color_status(v):
                return {"Ready": "color:#1e8449;font-weight:600",
                        "Upload with warnings": f"color:{REQ_COLORS['warning']}",
                        "Not ready": f"color:{REQ_COLORS['error']};font-weight:600"}.get(v, "")
            st.dataframe(style_map(df_sum.style, color_status, subset=["Status"]),
                         use_container_width=True, hide_index=True,
                         height=min(60 + 35 * len(df_sum), 320))

            # ----- detail, grouped: show product identity once per product -----
            st.markdown("**Issue details**")
            irows = []
            prev_row = None
            for rnum in sorted(by_row):
                grp = sorted(by_row[rnum], key=lambda x: 0 if x["severity"] == "error" else 1)
                first = True
                for i in grp:
                    pl = i["label"] or i["key"] or ""
                    irows.append({
                        "Row": rnum + 1 if first else "",
                        "Product ID / EAN": grp[0].get("product_id", "") if first else "",
                        "SKU": grp[0].get("sku", "") if first else "",
                        "Rule": i.get("rule", "Allegro"),
                        "Attribute (PL)": str(pl),
                        "Attribute (EN)": translate_label(str(i["key"] or pl), str(pl)),
                        "Severity": i["severity"].upper(),
                        "Issue": i["message"],
                    })
                    first = False
            df_iss = pd.DataFrame(irows)

            def color_sev(v):
                if v == "ERROR":
                    return f"color:{REQ_COLORS['error']};font-weight:600"
                if v == "WARNING":
                    return f"color:{REQ_COLORS['warning']}"
                return ""

            def color_rule(v):
                return "color:#6c3483;font-weight:600" if v == "SOP" else (
                    "color:#1f618d" if v == "Allegro" else "")

            styler = style_map(df_iss.style, color_sev, subset=["Severity"])
            styler = style_map(styler, color_rule, subset=["Rule"])
            st.dataframe(styler, use_container_width=True, height=460, hide_index=True)

            # CSV keeps the EAN/SKU on every row (better for spreadsheet use)
            csv_rows = []
            for rnum in sorted(by_row):
                grp = sorted(by_row[rnum], key=lambda x: 0 if x["severity"] == "error" else 1)
                for i in grp:
                    pl = i["label"] or i["key"] or ""
                    csv_rows.append({
                        "Row": rnum + 1,
                        "Product ID / EAN": i.get("product_id", ""),
                        "SKU": i.get("sku", ""),
                        "Title": cell_val(rnum, title_idx),
                        "Rule": i.get("rule", "Allegro"),
                        "Attribute (PL)": str(pl),
                        "Attribute (EN)": translate_label(str(i["key"] or pl), str(pl)),
                        "Severity": i["severity"].upper(),
                        "Issue": i["message"],
                    })
            st.download_button("Download issue report (CSV)",
                               pd.DataFrame(csv_rows).to_csv(index=False).encode("utf-8"),
                               "allegro_issues.csv", "text/csv")


if __name__ == "__main__":
    main()
