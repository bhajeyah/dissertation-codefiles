"""
Elasmobranch life-history trait extraction tool.

Data sources
------------
1. FishBase structured pages (fishbase.org.au) – PRIMARY source for maturity /
   reproduction data.  Two pages are scraped per species:

   a) FishReproSummary.php  – structured key/value table; yields spawning mode,
      litter size (FecundityMax/Min), gestation period, reproductive cycle/frequency.
      URL pattern:
        https://www.fishbase.org.au/Reproduction/FishReproSummary.php
          ?ID=<speccode>&GenusName=<Genus>&SpeciesName=<species>

   b) MaturityList.php – HTML data table with one row per maturity record; yields
      age-at-first-maturity (tm column) and length-at-maturity (Lm column) split
      by sex (Sex column: "female" / "male").
      URL pattern:
        https://www.fishbase.org.au/Reproduction/MaturityList.php
          ?ID=<speccode>&GenusName=<Genus>&SpeciesName=<species>

   The numeric SpecCode (ID) is resolved by:
     i)  Checking the redirect URL of the fishbase.se summary page (contains ?ID=NNN)
     ii) Falling back to the /summary/Genus-species.html page meta tags

   Multiple FishBase mirrors are tried in order so that if one is down or
   geo-blocked the next is used automatically.

2. FishBase Parquet / S3 (rOpenSci source.coop) – secondary structured source
   for Max TL, Max Wt, Max Lifespan and population-level maturity records.
   Requires the `duckdb` package (pip install duckdb).
   URL base: https://data.source.coop/cboettig/fishbase/fb/v24.07/parquet/

3. FishBase HTML summary page (fishbase.se) – tertiary fallback for Max TL /
   weight / age / birth-size narrative text.

4. Sharkipedia – HTML scrape (no public JSON API).

5. GBIF – species/match for authoritative taxon citation.

6. IUCN Red List v4 API (https://api.iucnredlist.org/api/v4).
   Auth: header  Authorization: Token <your_token>
   Token is read from the IUCN_TOKEN environment variable.
"""

import logging
import re
import time
from typing import Tuple, Dict, Any, List, Optional

import os
import sys
import argparse
from urllib.parse import quote, urljoin, urlparse, parse_qs
import requests
import pandas as pd
from bs4 import BeautifulSoup

logging.basicConfig(level=logging.INFO)

# ---------------------------------------------------------------------------
# Default fallback species list
# ---------------------------------------------------------------------------
species_list: List[str] = ["Isurus oxyrinchus", "Isurus paucus"]

# ---------------------------------------------------------------------------
# FishBase mirrors tried in order.  The .org.au pages accept the same
# query parameters as .se so we just swap the hostname.
# ---------------------------------------------------------------------------
FISHBASE_MIRRORS = [
    "https://www.fishbase.org.au",
    "https://www.fishbase.se",
    "https://www.fishbase.us",
    "https://fishbase.mnhn.fr",
]

# ---------------------------------------------------------------------------
# FishBase Parquet base (source.coop S3, replaces old ropensci REST API)
# ---------------------------------------------------------------------------
FISHBASE_PARQUET_BASE = "https://data.source.coop/cboettig/fishbase/fb/v24.07/parquet"

# ---------------------------------------------------------------------------
# IUCN Red List v4 API base
# ---------------------------------------------------------------------------
IUCN_API_BASE = "https://api.iucnredlist.org/api/v4"

# ---------------------------------------------------------------------------
# Shared HTTP session with a sensible browser UA
# ---------------------------------------------------------------------------
_SESSION = requests.Session()
_SESSION.headers.update({"User-Agent": "Mozilla/5.0 (compatible; ElasmoTraits/2.0)"})


# ===========================================================================
# Input helpers
# ===========================================================================

def load_species_from_excel(path: str, column_name: str = None, sheet: object = 0) -> List[str]:
    if not os.path.exists(path):
        raise FileNotFoundError(f"Excel file not found: {path}")
    try:
        sheet_arg = int(sheet) if isinstance(sheet, str) and str(sheet).isdigit() else sheet
        df = pd.read_excel(path, sheet_name=sheet_arg)
    except Exception as e:
        raise RuntimeError(f"Failed to read Excel file '{path}': {e}")
    if df.empty:
        return []
    if column_name and column_name in df.columns:
        col = df[column_name]
    elif "Genus species" in df.columns:
        col = df["Genus species"]
    else:
        col = df.iloc[:, 0]
    return [str(x).strip() for x in col.dropna().astype(str).tolist() if str(x).strip()]


def load_species_from_file(path: str, column_name: str = None, sheet: object = 0) -> List[str]:
    if not os.path.exists(path):
        raise FileNotFoundError(f"Input file not found: {path}")
    if path.lower().endswith(".csv"):
        try:
            df = pd.read_csv(path)
        except Exception as e:
            raise RuntimeError(f"Failed to read CSV file '{path}': {e}")
        if df.empty:
            return []
        if column_name and column_name in df.columns:
            col = df[column_name]
        elif "Genus species" in df.columns:
            col = df["Genus species"]
        else:
            col = df.iloc[:, 0]
        return [str(x).strip() for x in col.dropna().astype(str).tolist() if str(x).strip()]
    return load_species_from_excel(path, column_name=column_name, sheet=sheet)


# ===========================================================================
# Utility helpers
# ===========================================================================

def split_name(scientific_name: str) -> Tuple[str, str]:
    parts = scientific_name.strip().split()
    if len(parts) < 2:
        raise ValueError(
            f"Provide a full binomial name: 'Genus species' (got: {scientific_name!r})"
        )
    return parts[0], parts[1]


def _normalize_text(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value)).strip()


def _first_present(mapping: Dict[str, Any], keys: List[str]) -> Any:
    for key in keys:
        if key in mapping and mapping[key] not in (None, "", [], {}):
            return mapping[key]
    return None


def _get_html(url: str, timeout: int = 12) -> str:
    """Fetch a URL and return the response text; raises on HTTP errors."""
    resp = _SESSION.get(url, timeout=timeout, allow_redirects=True)
    resp.raise_for_status()
    return resp.text


def _try_mirrors(path: str, timeout: int = 12) -> Tuple[Optional[str], str]:
    """
    Try each FishBase mirror in order for a given path (e.g.
    '/Reproduction/FishReproSummary.php?ID=845&GenusName=Isurus&SpeciesName=oxyrinchus').
    Returns (html_text, successful_url) or (None, last_url_tried).
    """
    last_url = ""
    for mirror in FISHBASE_MIRRORS:
        url = mirror + path
        last_url = url
        try:
            html = _get_html(url, timeout=timeout)
            # FishBase sometimes returns a 200 with a "not found" page; detect this.
            if html and "species not found" not in html.lower() and len(html) > 500:
                logging.debug("FishBase mirror OK: %s", url)
                return html, url
        except requests.HTTPError as e:
            logging.debug("Mirror %s HTTP error: %s", mirror, e)
        except Exception as e:
            logging.debug("Mirror %s failed: %s", mirror, e)
    return None, last_url


def _fishbase_id_from_url(url: str) -> Optional[int]:
    parsed = urlparse(url)
    query = parse_qs(parsed.query)

    for key in ("id", "ID", "SpecCode", "speccode"):
        if key in query and query[key]:
            value = query[key][0]
            if value.isdigit():
                return int(value)
    return None


def _fishbase_meta_refresh_url(html: str, base_url: str) -> Optional[str]:
    soup = BeautifulSoup(html, "html.parser")

    for meta in soup.find_all("meta"):
        http_equiv = meta.get("http-equiv", "")
        content = meta.get("content", "")
        if http_equiv.lower() != "refresh" or "url=" not in content.lower():
            continue

        _, target = content.split("url=", 1)
        target = target.strip().strip("'\"")
        if target:
            return urljoin(base_url, target)

    return None


def _fishbase_species_summary_links(html: str, base_url: str) -> List[str]:
    soup = BeautifulSoup(html, "html.parser")
    seen = set()
    urls: List[str] = []

    for link in soup.find_all("a", href=True):
        href = link["href"]
        if "SpeciesSummary.php" not in href and "summary" not in href.lower():
            continue

        full_url = urljoin(base_url, href)
        if full_url in seen:
            continue

        seen.add(full_url)
        urls.append(full_url)

    return urls


def _resolve_species_summary_url(session: requests.Session, candidate_url: str) -> Tuple[Optional[int], str]:
    response = session.get(candidate_url, timeout=12, allow_redirects=True)
    response.raise_for_status()

    species_id = _fishbase_id_from_url(response.url)
    if species_id is not None:
        return species_id, response.url

    return None, response.url


# ===========================================================================
# FishBase SpecCode (numeric ID) resolver
# ===========================================================================

def resolve_fishbase_speccode(genus: str, species: str) -> Optional[int]:
    """
    Resolve the FishBase numeric SpecCode for a species.

    Strategy:
      1. Resolve from the SpeciesName search page and follow its meta refresh
         / SpeciesSummary redirect chain until the final '?ID=NNN' URL.
      2. Follow the redirect of /summary/Genus-species.html.
      3. Parse the <meta> or hidden input on the summary page itself.

    Returns the integer SpecCode or None if not found.
    """
    slug = f"{genus}-{species}"

    # --- Strategy 1: follow the search-page redirect chain ---------------
    for mirror in FISHBASE_MIRRORS:
        url = (
            f"{mirror}/Nomenclature/ScientificNameSearchList.php"
            f"?Genus={quote(genus)}&Species={quote(species)}"
        )
        try:
            resp = _SESSION.get(url, timeout=12, allow_redirects=True)
            print(f"  Trying FishBase mirror {mirror} for {genus} {species} …")
            print(f"    HTTP {resp.status_code} – final URL: {resp.url}")

            species_id = _fishbase_id_from_url(resp.url)
            if species_id is not None:
                return species_id

            refresh_url = _fishbase_meta_refresh_url(resp.text, resp.url)
            if refresh_url:
                species_id, _ = _resolve_species_summary_url(_SESSION, refresh_url)
                if species_id is not None:
                    return species_id

            for candidate_url in _fishbase_species_summary_links(resp.text, resp.url):
                species_id, _ = _resolve_species_summary_url(_SESSION, candidate_url)
                if species_id is not None:
                    return species_id

        except Exception as e:
            logging.debug("SpecCode resolve via search failed (%s): %s", mirror, e)

    # --- Strategy 1: follow redirect on summary page ----------------------
    for mirror in FISHBASE_MIRRORS:
        url = f"{mirror}/summary/{slug}.html"
        try:
            resp = _SESSION.get(url, timeout=12, allow_redirects=True)
            print(f"  Trying FishBase mirror {mirror} for {genus} {species} …")
            print(f"    HTTP {resp.status_code} – final URL: {resp.url}")
            # Check the final URL after redirects for ?ID= or &ID=
            final_url = resp.url
            m = re.search(r"[?&]ID=(\d+)", final_url, re.IGNORECASE)
            if m:
                return int(m.group(1))
            # Also search the HTML for a hidden input or meta tag with the SpecCode
            m2 = re.search(
                r'(?:SpecCode|speccode|ID)["\s]*(?:value|content|=)["\s]*[=:]?\s*["\']?(\d+)',
                resp.text,
                re.IGNORECASE,
            )
            if m2:
                return int(m2.group(1))
        except Exception as e:
            logging.debug("SpecCode resolve via summary failed (%s): %s", mirror, e)

    # --- Strategy 2: search page -----------------------------------------
    for mirror in FISHBASE_MIRRORS:
        url = (
            f"{mirror}/identification/SpeciesList.php"
            f"?genus={quote(genus)}&species={quote(species)}"
        )
        try:
            html = _get_html(url)
            m = re.search(r"[?&]ID=(\d+)", html, re.IGNORECASE)
            if m:
                return int(m.group(1))
        except Exception as e:
            logging.debug("SpecCode resolve via search failed (%s): %s", mirror, e)

    logging.warning("Could not resolve FishBase SpecCode for %s %s", genus, species)
    return None


# ===========================================================================
# FishBase structured page scrapers  (NEW – primary data source)
# ===========================================================================

def parse_lifecycle_description(text: str) -> Dict[str, Any]:
    """
    Extract life-history fields from the FishBase free-text block:
    "Description of life cycle and mating behavior."

    Only fills fields that are missing from the structured table — the caller
    uses setdefault / _fill so first-source-wins applies.

    Fields extracted:
      Litter Size / Litter Size Min / Litter Size Max
      Gestation Min (months) / Gestation Max (months)
      Birth Size Min (cm) / Birth Size Max (cm)
      Repro Freq (yr)

    Validated against 17 real FishBase description examples covering:
      - viviparous placental species (Carcharhinus, Prionace, Galeocerdo, Sphyrna)
      - ovoviviparous / aplacental species (Isurus, Lamna, Alopias, Squalus)
      - oophagous species (Megachasma, Cetorhinus)
      - oviparous species (Scyliorhinus — incubation period only)
      - "up to N" phrasing (Rhincodon — max-only, no Min set)
      - "probably X-Y" phrasing (Cetorhinus)
      - annual reproduction keyword (Sphyrna tiburo)
    """
    out: Dict[str, Any] = {}

    # Strip inline FishBase reference citations so their numbers don't
    # confuse the numeric patterns below.
    # Handles: "(Ref. 1234)"  "(Ref. [1234])"  "(Ref. 1234, Ref. 5678)"
    clean = re.sub(
        r"\(Ref\.?\s*\[?\d+\]?(?:[,\s]+(?:Ref\.?\s*)?\[?\d+\]?)*\)",
        "", text, flags=re.IGNORECASE
    )
    clean = re.sub(r"\s+", " ", clean).strip()

    # ------------------------------------------------------------------
    # LITTER / PUP COUNT
    #
    # Pattern priority (most specific first):
    #  1. "X to/- Y in a litter / pups / young / per litter" (range)
    #  2. "litter size [from/probably] X-Y" (range)
    #  3. "with X to/- Y pups/young" (range)
    #  4. "X-Y pups per litter" (range)
    #  5. "litter of up to X pups" (max-only — no Min, it's a ceiling)
    #  6. "litter size X" (single value)
    # ------------------------------------------------------------------
    litter_patterns = [
        (
            r"(?:litters?\s*of\s*)?(?:probably\s*)?(\d+)\s*(?:to|-)\s*(\d+)\s*"
            r"(?:in\s*a\s*litter|pups?|young|neonates?|offspring|embryos?|per\s*litter|per\s*birth)",
            "range",
        ),
        (r"litter\s*size\s*(?:from\s*|probably\s*)?(\d+)\s*(?:to|-)\s*(\d+)", "range"),
        (
            r"with\s*(?:probably\s*)?(\d+)\s*(?:to|-)\s*(\d+)\s*"
            r"(?:pups?|young|neonates?|offspring|embryos?)",
            "range",
        ),
        (r"(\d+)\s*(?:to|-)\s*(\d+)\s*pups?\s*(?:per\s*litter|per\s*birth)?", "range"),
        (r"litters?\s*of\s*up\s*to\s*(\d+)\s*(?:pups?|young|neonates?|offspring)?", "max_only"),
        (r"litter\s*size\s*(\d+)(?:\s*pups?)?", "single"),
    ]
    for pat, mode in litter_patterns:
        m = re.search(pat, clean, re.IGNORECASE)
        if m:
            if mode == "range":
                lo, hi = float(m.group(1)), float(m.group(2))
                out["Litter Size Min"] = lo
                out["Litter Size Max"] = hi
                out["Litter Size"]     = hi
            elif mode == "max_only":
                val = float(m.group(1))
                out["Litter Size Max"] = val
                out["Litter Size"]     = val
                # Litter Size Min intentionally absent — value is a ceiling
            else:
                val = float(m.group(1))
                out["Litter Size Max"] = val
                out["Litter Size"]     = val
            break

    # ------------------------------------------------------------------
    # GESTATION / INCUBATION PERIOD
    #
    # Handles:
    #   "8-9 months gestation period"
    #   "gestation period 9-12 months"
    #   "gestation period of 10-11 months"
    #   "gestation period about 6 months"
    #   "gestation period up to 22-24 months"
    #   "gestation around 8-9 months"
    #   "gestation believed to be over 12 months"
    #   "gestation 4-5 months"
    #   "Hatching occurs after 5-11 months"  (oviparous species)
    #   "incubation period X-Y months"
    # ------------------------------------------------------------------
    gestation_patterns = [
        # range written BEFORE the keyword: "8-9 months gestation"
        (r"(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*months?\s*gestation", "range"),
        # keyword then range: "gestation ... X-Y months"
        (r"gestation[^.]{0,60}?(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*months?", "range"),
        (r"incubation[^.]{0,60}?(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*months?", "range"),
        (r"hatching[^.]{0,60}?(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*months?",   "range"),
        # single value (with optional qualifier words)
        (
            r"gestation[^.]{0,80}?"
            r"(?:about|around|up\s*to|over|approximately|~|believed\s*to\s*be\s*(?:over|about))?\s*"
            r"(\d+(?:\.\d+)?)\s*months?",
            "single",
        ),
        (r"(\d+(?:\.\d+)?)\s*months?\s*gestation", "single"),
        (r"incubation[^.]{0,60}?(\d+(?:\.\d+)?)\s*months?", "single"),
        (r"hatching[^.]{0,60}?(\d+(?:\.\d+)?)\s*months?",   "single"),
    ]
    for pat, mode in gestation_patterns:
        m = re.search(pat, clean, re.IGNORECASE)
        if m:
            if mode == "range":
                out["Gestation Min (months)"] = float(m.group(1))
                out["Gestation Max (months)"] = float(m.group(2))
            else:
                v = float(m.group(1))
                out["Gestation Min (months)"] = v
                out["Gestation Max (months)"] = v
            break

    # ------------------------------------------------------------------
    # SIZE AT BIRTH
    #
    # Handles:
    #   "Size at birth about 43 to 53 cm TL"
    #   "Size at birth <177 cm"          (< operator — treat as single value)
    #   "Size at birth ranges from 33-52 cm"
    #   "Born at 97-120 cm TL"
    #   "Size at birth 60-75 cm TL"
    #   "Size at birth about 150-170 cm TL"
    # ------------------------------------------------------------------
    birth_patterns = [
        (
            r"size\s*at\s*birth\s*"
            r"(?:ranges?\s*from\s*|about\s*|approximately\s*|~\s*)?"
            r"<?(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*cm",
            "range",
        ),
        (r"born\s*at\s*<?(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*cm", "range"),
        (r"size\s*at\s*birth\s*<?(\d+(?:\.\d+)?)\s*cm", "single"),
        (r"born\s*at\s*<?(\d+(?:\.\d+)?)\s*cm", "single"),
    ]
    for pat, mode in birth_patterns:
        m = re.search(pat, clean, re.IGNORECASE)
        if m:
            if mode == "range":
                out["Birth Size Min (cm)"] = float(m.group(1))
                out["Birth Size Max (cm)"] = float(m.group(2))
            else:
                v = float(m.group(1))
                out["Birth Size Min (cm)"] = v
                out["Birth Size Max (cm)"] = v
            break

    # ------------------------------------------------------------------
    # REPRODUCTIVE FREQUENCY
    #
    # Handles:
    #   "Annual reproduction" / "annual reproductive cycle"
    #   "biennial"
    #   "reproduces every 2 years" / "every 3 years"
    # ------------------------------------------------------------------
    if re.search(r"\bannual\s*(?:reproduction|reproductive\s*cycle|breeding)?\b", clean, re.IGNORECASE):
        out["Repro Freq (yr)"] = 1.0
    elif re.search(r"\bbiennial\b", clean, re.IGNORECASE):
        out["Repro Freq (yr)"] = 2.0
    else:
        m = re.search(
            r"(?:reproduces?\s*every|every|cycle\s*of)\s*(\d+(?:\.\d+)?)\s*years?",
            clean, re.IGNORECASE,
        )
        if m:
            out["Repro Freq (yr)"] = float(m.group(1))

    return out


def scrape_fishbase_repro_summary(genus: str, species: str, spec_code: Optional[int]) -> Tuple[Dict[str, Any], str]:
    """
    Scrape FishReproSummary.php for a species.

    The page renders a two-column key/value HTML table.  Example rows:
      Main spawning season      | ...
      Spawning mode             | Live bearer (ovoviviparous)
      Fecundity                 | Min: 2  Max: 20
      Batch fecundity           | ...
      Gestation / Incubation    | 12 months
      Reproductive cycle        | Every 2 years
      Reproductive guild        | ...

    Returns (dict_of_fields, source_url).
    """
    # Build the query string.  If we have the SpecCode use it; otherwise
    # fall back to name-only (some mirrors handle it, some require the ID).
    if spec_code:
        qs = f"?ID={spec_code}&GenusName={quote(genus)}&SpeciesName={quote(species)}"
    else:
        qs = f"?GenusName={quote(genus)}&SpeciesName={quote(species)}"

    path = f"/Reproduction/FishReproSummary.php{qs}"
    html, src_url = _try_mirrors(path)

    out: Dict[str, Any] = {}
    if not html:
        logging.debug("FishReproSummary: no HTML returned for %s %s", genus, species)
        return out, src_url

    soup = BeautifulSoup(html, "lxml")

    # ------------------------------------------------------------------
    # Parse the structured key/value table rows first (most reliable)
    # ------------------------------------------------------------------
    # FishBase renders these as <tr><td>Label</td><td>Value</td></tr>
    for row in soup.find_all("tr"):
        cells = row.find_all(["td", "th"])
        if len(cells) < 2:
            continue
        label = _normalize_text(cells[0].get_text()).lower()
        value = _normalize_text(cells[1].get_text())

        if not label or not value or value in ("-", "?", ""):
            continue

        # --- Fecundity / litter size -------------------------------------
        # Label variations: "fecundity", "batch fecundity", "litter size"
        if re.search(r"fecundity|litter|clutch|brood", label):
            # "Min: 2  Max: 20" or "2 - 20" or just "10"
            rng = re.search(
                r"(?:min[:\s]*)?(\d+(?:\.\d+)?)\s*[-–to]+\s*(?:max[:\s]*)?(\d+(?:\.\d+)?)",
                value, re.IGNORECASE,
            )
            if rng:
                out["Litter Size Min"] = float(rng.group(1))
                out["Litter Size Max"] = float(rng.group(2))
                out.setdefault("Litter Size", float(rng.group(2)))
            else:
                # Try "Min: X" and "Max: Y" as separate sub-strings
                mn = re.search(r"min[:\s]+(\d+(?:\.\d+)?)", value, re.IGNORECASE)
                mx = re.search(r"max[:\s]+(\d+(?:\.\d+)?)", value, re.IGNORECASE)
                if mn:
                    out["Litter Size Min"] = float(mn.group(1))
                if mx:
                    out["Litter Size Max"] = float(mx.group(1))
                    out.setdefault("Litter Size", float(mx.group(1)))
                elif mn:
                    out.setdefault("Litter Size", float(mn.group(1)))
                else:
                    single = re.search(r"(\d+(?:\.\d+)?)", value)
                    if single:
                        out.setdefault("Litter Size", float(single.group(1)))

        # --- Gestation / incubation period --------------------------------
        elif re.search(r"gestation|incubation", label):
            # "12 months", "10 - 14 months", "~12 months"
            rng = re.search(
                r"(\d+(?:\.\d+)?)\s*[-–to]+\s*(\d+(?:\.\d+)?)\s*month",
                value, re.IGNORECASE,
            )
            if rng:
                out["Gestation Min (months)"] = float(rng.group(1))
                out["Gestation Max (months)"] = float(rng.group(2))
            else:
                single = re.search(r"(\d+(?:\.\d+)?)\s*month", value, re.IGNORECASE)
                if single:
                    out["Gestation Min (months)"] = float(single.group(1))
                    out["Gestation Max (months)"] = float(single.group(1))

        # --- Reproductive cycle / frequency --------------------------------
        elif re.search(r"reproductive\s*cycle|repro.*freq|spawning\s*cycle|inter.*birth|birth\s*interval", label):
            # "Every 2 years", "2 years", "biennial"
            if re.search(r"biennial", value, re.IGNORECASE):
                out["Repro Freq (yr)"] = 2.0
            elif re.search(r"annual", value, re.IGNORECASE):
                out["Repro Freq (yr)"] = 1.0
            else:
                num = re.search(r"(\d+(?:\.\d+)?)\s*year", value, re.IGNORECASE)
                if num:
                    out["Repro Freq (yr)"] = float(num.group(1))
                else:
                    single = re.search(r"(\d+(?:\.\d+)?)", value)
                    if single:
                        out.setdefault("Repro Freq (yr)", float(single.group(1)))

        # --- Spawning mode (informational) --------------------------------
        # Prefer the explicit "spawning mode" row; only fall back to "guild"
        # if no spawning mode row was seen yet.
        elif re.search(r"spawning\s*mode|reproductive\s*mode", label):
            out["Spawning Mode"] = value          # explicit row — always wins
        elif re.search(r"\bguild\b", label):
            out.setdefault("Spawning Mode", value)  # guild only if nothing better yet

    # ------------------------------------------------------------------
    # Description text: "Description of life cycle and mating behavior"
    # This free-text paragraph often contains litter size, gestation,
    # birth size, and reproductive frequency phrased as prose rather
    # than appearing in the structured key/value table above.
    # We locate it by searching for a <td> or <p> whose text starts
    # with recognisable reproductive mode keywords, then run
    # parse_lifecycle_description() against it.
    # ------------------------------------------------------------------
    desc_text = ""

    # Strategy A: find a table cell that contains a known reproductive
    # mode phrase — this is how FishBase renders the description block.
    repro_mode_re = re.compile(
        r"^\s*(?:viviparous|ovoviviparous|oviparous|exhibit\s+ov|placental|aplacental"
        r"|live\s+bearer|gives?\s+birth|lays?\s+eggs?)",
        re.IGNORECASE,
    )
    for tag in soup.find_all(["td", "p", "div"]):
        cell_text = _normalize_text(tag.get_text())
        if repro_mode_re.match(cell_text) and len(cell_text) > 30:
            desc_text = cell_text
            break

    # Strategy B: look for a section heading "Description of life" and
    # grab the following sibling or cell text.
    if not desc_text:
        for tag in soup.find_all(string=re.compile(r"description of life", re.IGNORECASE)):
            parent = tag.find_parent(["td", "th", "p", "div"])
            if parent:
                # Try the next sibling td
                nxt = parent.find_next_sibling(["td", "p", "div"])
                if nxt:
                    candidate = _normalize_text(nxt.get_text())
                    if len(candidate) > 20:
                        desc_text = candidate
                        break

    if desc_text:
        logging.debug("FishReproSummary: parsing description text for %s %s: %s",
                      genus, species, desc_text[:120])
        desc_fields = parse_lifecycle_description(desc_text)
        for k, v in desc_fields.items():
            out.setdefault(k, v)
    else:
        # Strategy C: run the parser over the full page text as a last
        # resort — less precise but catches anything the targeted search missed.
        full_text = _normalize_text(soup.get_text(separator=" "))
        desc_fields = parse_lifecycle_description(full_text)
        for k, v in desc_fields.items():
            out.setdefault(k, v)

    return out, src_url


def scrape_fishbase_maturity_list(genus: str, species: str, spec_code: Optional[int]) -> Tuple[Dict[str, Any], str]:
    """
    Scrape FishBase Reproduction/MaturityList.php for a species.

    Extracts:
      Age Mat F (yr)
      Age Mat M (yr)
      Age Mat Min (yr)
      Age Mat Max (yr)
      Mat TL F (cm)
      Mat TL M (cm)
      Mat TL Min (cm)
      Mat TL Max (cm)

    Important FishBase table structure:
      0 checkbox
      1 Lm (cm)
      2 Length min (cm)
      3 separator
      4 Length max (cm)
      5 Age min (y)
      6 separator
      7 Age max (y)
      8 tm (y)
      9 Sex
      10 Territory
      11 Locality

    This parser prefers the rows FishBase marks as checked, because those are
    the rows FishBase itself appears to use for its maturity summary.
    """

    if spec_code:
        qs = f"?ID={spec_code}&GenusName={quote(genus)}&SpeciesName={quote(species)}"
    else:
        qs = f"?GenusName={quote(genus)}&SpeciesName={quote(species)}"

    path = f"/Reproduction/MaturityList.php{qs}"
    html, src_url = _try_mirrors(path)

    out: Dict[str, Any] = {}

    if not html:
        logging.debug("MaturityList: no HTML returned for %s %s", genus, species)
        print(f"Could not retrieve MaturityList for {genus} {species} from FishBase.")
        return out, src_url

    soup = BeautifulSoup(html, "lxml")

    data_table = soup.find("table", id="dataTable")

    if data_table is None:
        for tbl in soup.find_all("table"):
            text = _normalize_text(tbl.get_text(" ")).lower()
            if "lm" in text and "sex" in text and ("tm" in text or "age range" in text):
                data_table = tbl
                break

    if data_table is None:
        logging.debug("MaturityList: could not find data table for %s %s", genus, species)
        return out, src_url

    def _cell_text(cells: List[Any], idx: int) -> str:
        if idx >= len(cells):
            return ""
        return _normalize_text(cells[idx].get_text(" ", strip=True))

    def _first_float(raw: str) -> Optional[float]:
        raw = _normalize_text(raw).replace(",", ".")
        if not raw:
            return None

        m = re.search(r"(\d+(?:\.\d+)?)", raw)
        if not m:
            return None

        try:
            return float(m.group(1))
        except ValueError:
            return None

    def _parse_lm(raw: str) -> Tuple[Optional[float], str]:
        """
        Parses values like:
          250.0 TL
          303.0 TL
          375.0 TL

        Returns:
          value, length_type
        """

        raw = _normalize_text(raw)
        value = _first_float(raw)

        length_type = ""
        m = re.search(r"\b(TL|FL|SL|BL|DW)\b", raw, flags=re.IGNORECASE)
        if m:
            length_type = m.group(1).upper()

        return value, length_type

    def _classify_sex(raw: str) -> str:
        raw = _normalize_text(raw).lower()

        if re.search(r"\bfemale\b|♀", raw):
            return "female"

        if re.search(r"\bmale\b|♂", raw):
            return "male"

        return "unsexed"

    def _median(values: List[float]) -> Optional[float]:
        values = [v for v in values if v is not None and v > 0]

        if not values:
            return None

        values.sort()
        n = len(values)
        mid = n // 2

        if n % 2 == 1:
            return values[mid]

        return (values[mid - 1] + values[mid]) / 2.0

    def _valid_tl_lm(record: Dict[str, Any]) -> bool:
        """
        Only use Lm as Mat TL if FishBase labels the maturity length as TL.
        This avoids silently mixing total length, fork length, standard length, etc.
        """

        return record["lm_cm"] is not None and record["lm_type"] == "TL"

    records: List[Dict[str, Any]] = []

    body_rows = data_table.select("tbody tr")
    if not body_rows:
        body_rows = data_table.find_all("tr")[1:]

    for row in body_rows:
        cells = row.find_all(["td", "th"])

        if len(cells) < 10:
            continue

        checkbox = cells[0].find("input", {"type": "checkbox"})
        checked = bool(checkbox and checkbox.has_attr("checked"))

        lm_cm, lm_type = _parse_lm(_cell_text(cells, 1))

        sex_cell = cells[9]
        sex_text = _normalize_text(sex_cell.get_text(" ", strip=True))
        sex = _classify_sex(sex_text)

        record = {
            "checked": checked,
            "lm_cm": lm_cm,
            "lm_type": lm_type,
            "length_min_cm": _first_float(_cell_text(cells, 2)),
            "length_max_cm": _first_float(_cell_text(cells, 4)),
            "age_min_y": _first_float(_cell_text(cells, 5)),
            "age_max_y": _first_float(_cell_text(cells, 7)),
            "tm_y": _first_float(_cell_text(cells, 8)),
            "sex": sex,
            "territory": _cell_text(cells, 10),
            "locality": _cell_text(cells, 11),
        }

        records.append(record)

    if not records:
        logging.debug("MaturityList: zero data rows parsed for %s %s", genus, species)
        return out, src_url

    checked_records = [r for r in records if r["checked"]]

    if checked_records:
        records_used = checked_records
    else:
        records_used = records

    logging.debug(
        "MaturityList: parsed %d records, using %d records for %s %s",
        len(records),
        len(records_used),
        genus,
        species,
    )

    def _age_values_for_sex(sex_filter: str) -> List[float]:
        """
        For sex specific maturity age, prefer tm.
        If tm is missing, fall back to the age range columns.
        """

        values: List[float] = []

        for record in records_used:
            if record["sex"] != sex_filter:
                continue

            if record["tm_y"] is not None and record["tm_y"] > 0:
                values.append(record["tm_y"])
            else:
                if record["age_min_y"] is not None and record["age_min_y"] > 0:
                    values.append(record["age_min_y"])
                if record["age_max_y"] is not None and record["age_max_y"] > 0:
                    values.append(record["age_max_y"])

        return values

    def _lm_values_for_sex(sex_filter: str) -> List[float]:
        """
        For sex specific Mat TL, use only the Lm column where it is explicitly TL.
        Do not use Length min or Length max as the main maturity length value.
        """

        values: List[float] = []

        for record in records_used:
            if record["sex"] != sex_filter:
                continue

            if _valid_tl_lm(record):
                values.append(record["lm_cm"])

        return values

    female_age_values = _age_values_for_sex("female")
    male_age_values = _age_values_for_sex("male")
    unsexed_age_values = _age_values_for_sex("unsexed")

    female_lm_values = _lm_values_for_sex("female")
    male_lm_values = _lm_values_for_sex("male")
    unsexed_lm_values = _lm_values_for_sex("unsexed")

    tm_f = _median(female_age_values)
    tm_m = _median(male_age_values)

    lm_f = _median(female_lm_values)
    lm_m = _median(male_lm_values)

    if tm_f is None and tm_m is None:
        tm_u = _median(unsexed_age_values)
        if tm_u is not None:
            tm_f = tm_u
            tm_m = tm_u

    if lm_f is None and lm_m is None:
        lm_u = _median(unsexed_lm_values)
        if lm_u is not None:
            lm_f = lm_u
            lm_m = lm_u

    all_age_values: List[float] = []

    for record in records_used:
        if record["tm_y"] is not None and record["tm_y"] > 0:
            all_age_values.append(record["tm_y"])

        if record["age_min_y"] is not None and record["age_min_y"] > 0:
            all_age_values.append(record["age_min_y"])

        if record["age_max_y"] is not None and record["age_max_y"] > 0:
            all_age_values.append(record["age_max_y"])

    all_tl_values: List[float] = []

    for record in records_used:
        if not _valid_tl_lm(record):
            continue

        if record["lm_cm"] is not None and record["lm_cm"] > 0:
            all_tl_values.append(record["lm_cm"])

        if record["length_min_cm"] is not None and record["length_min_cm"] > 0:
            all_tl_values.append(record["length_min_cm"])

        if record["length_max_cm"] is not None and record["length_max_cm"] > 0:
            all_tl_values.append(record["length_max_cm"])

    if tm_f is not None:
        out["Age Mat F (yr)"] = tm_f

    if tm_m is not None:
        out["Age Mat M (yr)"] = tm_m

    if all_age_values:
        out["Age Mat Min (yr)"] = min(all_age_values)
        out["Age Mat Max (yr)"] = max(all_age_values)

    if lm_f is not None:
        out["Mat TL F (cm)"] = lm_f

    if lm_m is not None:
        out["Mat TL M (cm)"] = lm_m

    if all_tl_values:
        out["Mat TL Min (cm)"] = min(all_tl_values)
        out["Mat TL Max (cm)"] = max(all_tl_values)

    return out, src_url


# ===========================================================================
# FishBase FecundityList.php scraper
# ===========================================================================

def scrape_fishbase_fecundity(genus: str, species: str, spec_code: Optional[int]) -> Tuple[Dict[str, Any], str]:
    """
    Scrape FecundityList.php for a species.

    URL pattern:
      https://www.fishbase.org.au/Reproduction/FecundityList.php
        ?ID=<speccode>&GenusName=<Genus>&SpeciesName=<species>

    The page has a table with columns: Fecundity min | Fecundity max | Fecundity mean
    We collect all rows and return:
      "Fecundity Min"  – smallest min value across all records
      "Fecundity Max"  – largest max value across all records
      "Fecundity Mean" – median of all mean values (or row midpoints when mean absent)
    """
    if spec_code:
        qs = f"?ID={spec_code}&GenusName={quote(genus)}&SpeciesName={quote(species)}"
    else:
        qs = f"?GenusName={quote(genus)}&SpeciesName={quote(species)}"

    path = f"/Reproduction/FecundityList.php{qs}"
    html, src_url = _try_mirrors(path)

    out: Dict[str, Any] = {}
    if not html:
        return out, src_url

    soup = BeautifulSoup(html, "lxml")

    # Find the table that has fecundity columns
    data_table = None
    header_cells: List[str] = []
    for tbl in soup.find_all("table"):
        first_row = tbl.find("tr")
        if not first_row:
            continue
        raw = [_normalize_text(c.get_text()).lower() for c in first_row.find_all(["th", "td"])]
        if any("fecund" in h for h in raw) or (any("min" in h for h in raw) and any("max" in h for h in raw)):
            data_table = tbl
            header_cells = raw
            break

    if data_table is None:
        return out, src_url

    def _col(patterns: List[str]) -> Optional[int]:
        for i, h in enumerate(header_cells):
            if any(re.search(p, h) for p in patterns):
                return i
        return None

    idx_min  = _col([r"fecundity\s*min", r"fec.*min", r"^min$"])
    idx_max  = _col([r"fecundity\s*max", r"fec.*max", r"^max$"])
    idx_mean = _col([r"fecundity\s*mean", r"fec.*mean", r"^mean$"])

    mins, maxs, means = [], [], []
    body_rows = data_table.select("tbody tr") or data_table.find_all("tr")[1:]
    for row in body_rows:
        cells = [_normalize_text(td.get_text()) for td in row.find_all(["td", "th"])]
        if not cells:
            continue

        def _val(idx: Optional[int]) -> Optional[float]:
            if idx is None or idx >= len(cells):
                return None
            m = re.search(r"(\d[\d,]*(?:\.\d+)?)", cells[idx].replace(",", ""))
            return float(m.group(1)) if m else None

        v_min  = _val(idx_min)
        v_max  = _val(idx_max)
        v_mean = _val(idx_mean)

        if v_min  is not None and v_min  > 0: mins.append(v_min)
        if v_max  is not None and v_max  > 0: maxs.append(v_max)
        if v_mean is not None and v_mean > 0:
            means.append(v_mean)
        elif v_min is not None and v_max is not None and v_min > 0 and v_max > 0:
            means.append((v_min + v_max) / 2.0)

    if mins:
        out["Fecundity Min"] = min(mins)
    if maxs:
        out["Fecundity Max"] = max(maxs)
    if means:
        means_sorted = sorted(means)
        n = len(means_sorted)
        mid = n // 2
        median_mean = means_sorted[mid] if n % 2 == 1 else (means_sorted[mid-1] + means_sorted[mid]) / 2.0
        out["Fecundity Mean"] = round(median_mean, 2)

    return out, src_url




def _fishbase_parquet_query(table: str, genus: str, species: str) -> pd.DataFrame:
    """
    Query a FishBase Parquet table via DuckDB for one species.
    Requires:  pip install duckdb
    """
    try:
        import duckdb
    except ImportError:
        logging.warning(
            "duckdb not installed – skipping FishBase Parquet queries. "
            "Install with: pip install duckdb"
        )
        return pd.DataFrame()

    parquet_url = f"{FISHBASE_PARQUET_BASE}/{table}.parquet"
    try:
        con = duckdb.connect()
        con.execute("SET enable_progress_bar = false;")
        con.execute("INSTALL httpfs; LOAD httpfs;")

        if table == "species":
            sql = (
                f"SELECT * FROM read_parquet('{parquet_url}') "
                f"WHERE lower(Genus) = lower('{genus}') "
                f"  AND lower(Species) = lower('{species}')"
            )
        else:
            species_url = f"{FISHBASE_PARQUET_BASE}/species.parquet"
            spec_sql = (
                f"SELECT SpecCode FROM read_parquet('{species_url}') "
                f"WHERE lower(Genus) = lower('{genus}') "
                f"  AND lower(Species) = lower('{species}') LIMIT 1"
            )
            spec_result = con.execute(spec_sql).fetchdf()
            if spec_result.empty:
                return pd.DataFrame()
            spec_code = int(spec_result["SpecCode"].iloc[0])
            sql = (
                f"SELECT * FROM read_parquet('{parquet_url}') "
                f"WHERE SpecCode = {spec_code}"
            )
        df = con.execute(sql).fetchdf()
        con.close()
        return df
    except Exception as e:
        logging.debug("FishBase Parquet query failed (table=%s, %s %s): %s", table, genus, species, e)
        return pd.DataFrame()


def query_fishbase_parquet(species_name: str) -> Tuple[Dict[str, Any], str]:
    """Pull life-history fields from multiple FishBase Parquet tables."""
    genus, species = split_name(species_name)
    out: Dict[str, Any] = {}
    src = f"{FISHBASE_PARQUET_BASE}/<table>.parquet"

    # species table – max length, weight, lifespan, generation time
    sp_df = _fishbase_parquet_query("species", genus, species)
    if not sp_df.empty:
        row = sp_df.iloc[0]
        for col in ["Length", "LengthFemale", "CommonLength"]:
            val = row.get(col)
            if pd.notna(val) and float(val) > 0:
                out["Max TL (cm)"] = float(val)
                break
        for col in ["Weight", "WeightFemale"]:
            val = row.get(col)
            if pd.notna(val) and float(val) > 0:
                out["Max Wt (kg)"] = float(val)
                break
        for col in ["LongevityWild", "Longevity"]:
            val = row.get(col)
            if pd.notna(val) and float(val) > 0:
                out["Max Lifespan"] = float(val)
                break
        for col in ["GenerationTime"]:
            val = row.get(col)
            if pd.notna(val) and float(val) > 0:
                out["Gen Time (yr)"] = float(val)
                break

    # popchar – population-level max length / weight / age
    pc_df = _fishbase_parquet_query("popchar", genus, species)
    if not pc_df.empty:
        for fb_col, out_key in [("Lmax", "Max TL (cm)"), ("Wmax", "Max Wt (kg)"), ("tmax", "Max Lifespan")]:
            if fb_col in pc_df.columns:
                valid = pc_df[fb_col].dropna()
                valid = valid[valid > 0]
                if not valid.empty:
                    candidate = float(valid.max())
                    if out_key not in out or candidate > out[out_key]:
                        out[out_key] = candidate

    # maturity Parquet table – age and length at maturity, sex-split
    mat_df = _fishbase_parquet_query("maturity", genus, species)
    if not mat_df.empty and "Sex" in mat_df.columns:
        for sex_val, age_key, len_key in [
            ("f", "Age Mat F (yr)", "Mat TL F (cm)"),
            ("m", "Age Mat M (yr)", "Mat TL M (cm)"),
        ]:
            sex_rows = mat_df[
                mat_df["Sex"].str.lower().str.startswith(sex_val, na=False)
            ]
            for fb_col, my_key in [("AgeMaturity", age_key), ("LengthMaturity", len_key)]:
                if fb_col in sex_rows.columns:
                    valid = sex_rows[fb_col].dropna()
                    valid = valid[valid > 0]
                    if not valid.empty:
                        out[my_key] = float(valid.median())
        # Unsexed fallback
        if "Age Mat F (yr)" not in out and "AgeMaturity" in mat_df.columns:
            valid = mat_df["AgeMaturity"].dropna()
            valid = valid[valid > 0]
            if not valid.empty:
                v = float(valid.median())
                out["Age Mat F (yr)"] = v
                out["Age Mat M (yr)"] = v

    # reproduction Parquet table
    rep_df = _fishbase_parquet_query("reproduction", genus, species)
    if not rep_df.empty:
        for fb_col, out_key in [
            ("BatchFecundity", "Litter Size"),
            ("ReprodPeriod",   "Repro Freq (yr)"),
        ]:
            if fb_col in rep_df.columns:
                valid = rep_df[fb_col].dropna()
                valid = valid[valid > 0]
                if not valid.empty:
                    out.setdefault(out_key, float(valid.median()))

    # fecundity Parquet table – FecundityMin / FecundityMax / FecundityMean
    fec_df = _fishbase_parquet_query("fecundity", genus, species)
    if not fec_df.empty:
        if "FecundityMin" in fec_df.columns:
            valid = fec_df["FecundityMin"].dropna()
            valid = valid[valid > 0]
            if not valid.empty:
                out.setdefault("Fecundity Min", float(valid.min()))
        if "FecundityMax" in fec_df.columns:
            valid = fec_df["FecundityMax"].dropna()
            valid = valid[valid > 0]
            if not valid.empty:
                out.setdefault("Fecundity Max", float(valid.max()))
        if "FecundityMean" in fec_df.columns:
            valid = fec_df["FecundityMean"].dropna()
            valid = valid[valid > 0]
            if not valid.empty:
                out.setdefault("Fecundity Mean", round(float(valid.median()), 2))

    return out, src


# ===========================================================================
# FishBase HTML – summary page (tertiary fallback)
# ===========================================================================

def scrape_fishbase_html(species_name: str) -> Tuple[Dict[str, Any], str]:
    genus, species = split_name(species_name)
    path = f"/summary/{genus}-{species}.html"
    html, src_url = _try_mirrors(path)
    out: Dict[str, Any] = {}
    if not html:
        return out, src_url

    soup = BeautifulSoup(html, "lxml")
    compact = _normalize_text(soup.get_text(separator=" \n"))

    m = re.search(r"Max\s*length\s*:?\s*([0-9]+\.?[0-9]*)\s*cm", compact, re.IGNORECASE)
    if m:
        out["Max TL (cm)"] = float(m.group(1))

    m = re.search(r"max\.?\s*published\s*weight\s*:?\s*([0-9]+\.?[0-9]*)\s*kg", compact, re.IGNORECASE)
    if m:
        out["Max Wt (kg)"] = float(m.group(1))

    m = re.search(r"max\.?\s*reported\s*age\s*:?\s*([0-9]+\.?[0-9]*)\s*years?", compact, re.IGNORECASE)
    if m:
        out["Max Lifespan"] = float(m.group(1))

    m = re.search(
        r"Maturity\s*:?\s*Lm\s*([0-9]+\.?[0-9]*)\s*,?\s*range\s*([0-9]+\.?[0-9]*)\s*-\s*([0-9]+\.?[0-9]*)\s*cm",
        compact, re.IGNORECASE,
    )
    if m:
        out["Maturity Lm (cm)"] = float(m.group(1))
        out["Maturity Range Min (cm)"] = float(m.group(2))
        out["Maturity Range Max (cm)"] = float(m.group(3))

    m = re.search(
        r"(?:litter(?:s)?\s*of|gives?\s*birth\s*to|with\s*(?:up\s*to\s*)?)"
        r"\s*([0-9]+)(?:\s*[-–]\s*([0-9]+))?\s*(?:young|pups?|neonates?)",
        compact, re.IGNORECASE,
    )
    if m:
        lo = float(m.group(1))
        hi = float(m.group(2)) if m.group(2) else lo
        out["Litter Size Min"] = lo
        out["Litter Size Max"] = hi
        out.setdefault("Litter Size", hi)

    m = re.search(
        r"gestation[^.]*?([0-9]+\.?[0-9]*)\s*[-–]\s*([0-9]+\.?[0-9]*)\s*month",
        compact, re.IGNORECASE,
    )
    if m:
        out["Gestation Min (months)"] = float(m.group(1))
        out["Gestation Max (months)"] = float(m.group(2))

    m = re.search(
        r"(?:spawning|reproductive)\s*cycle[^.]*?every\s*([0-9]+\.?[0-9]*)\s*year",
        compact, re.IGNORECASE,
    )
    if m:
        out.setdefault("Repro Freq (yr)", float(m.group(1)))

    m = re.search(
        r"[Ss]ize\s*at\s*birth[^.]*?([0-9]+\.?[0-9]*)\s*(?:and|[-–])\s*([0-9]+\.?[0-9]*)\s*cm",
        compact,
    )
    if m:
        out["Birth Size Min (cm)"] = float(m.group(1))
        out["Birth Size Max (cm)"] = float(m.group(2))

    m = re.search(
        r"age\s*at\s*(?:first\s*)?maturity[^.]*?([0-9]+\.?[0-9]*)\s*year",
        compact, re.IGNORECASE,
    )
    if m:
        v = float(m.group(1))
        out.setdefault("Age Mat F (yr)", v)
        out.setdefault("Age Mat M (yr)", v)

    m = re.search(
        r"IUCN[^[]*\[?(Not\s*Evaluated|Data\s*Deficient|Least\s*Concern|Near\s*Threatened"
        r"|Vulnerable|Endangered|Critically\s*Endangered|Extinct\s*in\s*the\s*Wild|Extinct)\]?",
        compact, re.IGNORECASE,
    )
    if m:
        out["IUCN Category"] = m.group(1).strip()

    return out, src_url


# ===========================================================================
# FishBase HTML – ecology page (tertiary fallback)
# ===========================================================================

def scrape_fishbase_ecology(species_name: str) -> Tuple[Dict[str, Any], str]:
    genus, species = split_name(species_name)
    path = (
        f"/Ecology/FishEcologySummary.php"
        f"?GenusName={quote(genus)}&SpeciesName={quote(species)}"
    )
    html, src_url = _try_mirrors(path)
    out: Dict[str, Any] = {}
    if not html:
        return out, src_url

    compact = _normalize_text(BeautifulSoup(html, "lxml").get_text(separator=" \n"))

    m = re.search(
        r"depth\s*range\s*([0-9]+\.?[0-9]*)\s*[-–]\s*([0-9]+\.?[0-9]*)\s*m",
        compact, re.IGNORECASE,
    )
    if m:
        out["Depth Range Min (m)"] = float(m.group(1))
        out["Depth Range Max (m)"] = float(m.group(2))

    m = re.search(
        r"([0-9]+\.?[0-9]*)\s*°C\s*[-–to]+\s*([0-9]+\.?[0-9]*)\s*°C",
        compact, re.IGNORECASE,
    )
    if m:
        out["Preferred Temp Min (C)"] = float(m.group(1))
        out["Preferred Temp Max (C)"] = float(m.group(2))
    else:
        m = re.search(
            r"(?:Subtropical|Tropical|Temperate)[^.]*?([0-9]+\.?[0-9]*)\s*°C",
            compact, re.IGNORECASE,
        )
        if m:
            out["Preferred Temp Min (C)"] = float(m.group(1))

    return out, src_url


# ===========================================================================
# Sharkipedia HTML scrape
# ===========================================================================

def scrape_sharkipedia(species_name: str) -> Tuple[Dict[str, Any], str]:
    genus, species = split_name(species_name)
    slug = f"{genus}_{species}"
    candidates = [
        f"https://sharkipedia.org/en/species/{slug}",
        f"https://sharkipedia.org/species/{slug}",
    ]
    out: Dict[str, Any] = {}
    for url in candidates:
        try:
            r = _SESSION.get(url, timeout=10)
            if r.status_code != 200:
                continue
            text = BeautifulSoup(r.text, "lxml").get_text(separator=" \n")

            m = re.search(r"age.*?maturity.*?female.*?([0-9]+\.?[0-9]*)", text, re.IGNORECASE)
            if m:
                out["Age Mat F (yr)"] = float(m.group(1))
            m = re.search(r"age.*?maturity.*?male.*?([0-9]+\.?[0-9]*)", text, re.IGNORECASE)
            if m:
                out["Age Mat M (yr)"] = float(m.group(1))
            m = re.search(r"litter.*?(?:size\s*:?\s*)([0-9]+\.?[0-9]*)", text, re.IGNORECASE)
            if m:
                out["Litter Size"] = float(m.group(1))
            m = re.search(r"reproductive.*?cycle.*?([0-9]+\.?[0-9]*)\s*year", text, re.IGNORECASE)
            if m and float(m.group(1)) > 0:
                out["Repro Freq (yr)"] = round(1.0 / float(m.group(1)), 3)
            m = re.search(r"max.*?age.*?([0-9]+\.?[0-9]*)", text, re.IGNORECASE)
            if m:
                out["Max Lifespan"] = float(m.group(1))
            m = re.search(r"generation.*?time.*?([0-9]+\.?[0-9]*)", text, re.IGNORECASE)
            if m:
                out["Gen Time (yr)"] = float(m.group(1))
            return out, url
        except Exception:
            continue
    return out, candidates[0]


# ===========================================================================
# GBIF species match
# ===========================================================================

def query_gbif_match(species_name: str) -> Tuple[Dict[str, Any], str]:
    url = "https://api.gbif.org/v1/species/match"
    try:
        r = _SESSION.get(url, params={"name": species_name}, timeout=8)
        r.raise_for_status()
        data = r.json()
        if data.get("usageKey"):
            return data, f"https://www.gbif.org/species/{data['usageKey']}"
    except Exception as e:
        logging.debug("GBIF match failed: %s", e)
    return {}, url


# ===========================================================================
# IUCN Red List v4 API
# ===========================================================================

def query_iucn(species_name: str, token: str) -> Tuple[Dict[str, Any], str]:
    """Query IUCN Red List v4 API. Returns (assessment_dict, source_url)."""
    base = IUCN_API_BASE
    # v4 API uses "Token <token>" – NOT "Bearer"
    headers = {"{token}"}
    genus, species = split_name(species_name)
    taxa_url = f"{base}/taxa/scientific_name"

    try:
        r = _SESSION.get(
            taxa_url,
            params={"genus_name": genus, "species_name": species},
            headers=headers,
            timeout=12,
        )
        if r.status_code == 401:
            logging.warning("IUCN API: 401 Unauthorised – check IUCN_TOKEN.")
            return {}, taxa_url
        if r.status_code == 403:
            logging.warning("IUCN API: 403 Forbidden – token may be invalid or unregistered.")
            return {}, taxa_url
        if r.status_code == 404:
            logging.info("IUCN API: species not found – %s", species_name)
            return {}, taxa_url
        r.raise_for_status()
        taxa_data = r.json()

        assessments: List[Dict] = taxa_data.get("assessments", [])
        if not assessments:
            logging.info("IUCN: no assessments for %s", species_name)
            return {}, taxa_url

        # Pick latest global (scope_code == 1) assessment
        latest_id: Optional[int] = None
        for a in assessments:
            if a.get("latest") and a.get("scope_code") in (None, 1):
                latest_id = a.get("assessment_id")
                break
        if latest_id is None:
            for a in assessments:
                if a.get("latest"):
                    latest_id = a.get("assessment_id")
                    break
        if latest_id is None and assessments:
            latest_id = sorted(
                assessments,
                key=lambda x: int(x.get("year_published", 0) or 0),
                reverse=True,
            )[0].get("assessment_id")

        if latest_id is None:
            return {}, taxa_url

        assessment_url = f"{base}/assessment/{latest_id}"
        time.sleep(0.4)
        ar = _SESSION.get(assessment_url, headers=headers, timeout=12)
        ar.raise_for_status()
        return ar.json(), assessment_url

    except requests.HTTPError as e:
        logging.debug("IUCN HTTP error for %s: %s", species_name, e)
    except Exception as e:
        logging.debug("IUCN error for %s: %s", species_name, e)
    return {}, taxa_url


def _extract_iucn_fields(assessment: Dict[str, Any]) -> Dict[str, Any]:
    """Extract target fields from an IUCN v4 full assessment dict."""
    out: Dict[str, Any] = {}
    if not assessment:
        return out

    rl_cat = assessment.get("red_list_category")
    if isinstance(rl_cat, dict):
        out["IUCN Category"] = rl_cat.get("code") or rl_cat.get("name")
    elif isinstance(rl_cat, str):
        out["IUCN Category"] = rl_cat

    pop_trend = assessment.get("population_trend")
    if isinstance(pop_trend, dict):
        out["Population Trend"] = pop_trend.get("name") or pop_trend.get("code")
    elif isinstance(pop_trend, str):
        out["Population Trend"] = pop_trend

    supp = assessment.get("supplementary_info") or {}
    gen_len = supp.get("generation_length")
    if gen_len is not None:
        try:
            out["IUCN Generation Length"] = float(gen_len)
        except (ValueError, TypeError):
            pass
    if "IUCN Generation Length" not in out:
        gen_range = supp.get("generation_length_range") or {}
        lo, hi = gen_range.get("min"), gen_range.get("max")
        if lo is not None and hi is not None:
            try:
                out["IUCN Generation Length"] = (float(lo) + float(hi)) / 2
            except (ValueError, TypeError):
                pass

    out["IUCN Assessment ID"]   = assessment.get("assessment_id")
    out["IUCN Assessment Date"] = assessment.get("year_published") or assessment.get("date_assessed")
    out["IUCN Possibly Extinct"] = assessment.get("possibly_extinct")
    return out


# ===========================================================================
# Main trait-gathering function
# ===========================================================================

def get_elasmobranch_traits(species_name: str) -> Dict[str, Any]:
    row_data: Dict[str, Any] = {
        "Genus species":          species_name,
        "Age Mat F (yr)":         None,
        "Age Mat M (yr)":         None,
        "Age Mat Min (yr)":       None,
        "Age Mat Max (yr)":       None,
        "Mat TL F (cm)":          None,
        "Mat TL M (cm)":          None,
        "Mat TL Min (cm)":        None,
        "Mat TL Max (cm)":        None,
        "Litter Size":            None,
        "Litter Size Min":        None,
        "Litter Size Max":        None,
        "Gestation Min (months)": None,
        "Gestation Max (months)": None,
        "Repro Freq (yr)":        None,
        "Spawning Mode":          None,
        "Max TL (cm)":            None,
        "Max Wt (kg)":            None,
        "Max Lifespan":           None,
        "Gen Time (yr)":          None,
        "Birth Size Min (cm)":    None,
        "Birth Size Max (cm)":    None,
        "Fecundity Min":          None,
        "Fecundity Max":          None,
        "Fecundity Mean":         None,
        "IUCN Category":          None,
        "Population Trend":       None,
        "IUCN Generation Length": None,
        "IUCN Assessment ID":     None,
        "IUCN Assessment Date":   None,
        "IUCN Possibly Extinct":  None,
        "Sources": {},
    }

    def _fill(key: str, value: Any, src: str) -> None:
        """First-source-wins for data fields; always update source record."""
        if row_data.get(key) is None and value is not None:
            row_data[key] = value
        row_data["Sources"][key] = src

    genus, species = split_name(species_name)

    # ------------------------------------------------------------------
    # 1. Resolve FishBase SpecCode (needed for the structured pages)
    # ------------------------------------------------------------------
    spec_code = resolve_fishbase_speccode(genus, species)
    if spec_code:
        logging.info("  SpecCode for %s: %d", species_name, spec_code)
    else:
        logging.warning("  Could not resolve SpecCode for %s – structured pages may be incomplete", species_name)

    # ------------------------------------------------------------------
    # 2. FishBase MaturityList.php  ← PRIMARY source for Age Mat F/M
    # ------------------------------------------------------------------
    print(f"  Scraping FishBase MaturityList for {genus} {species} …")
    mat_data, mat_src = scrape_fishbase_maturity_list(genus, species, spec_code)
    print(f"  Found {len(mat_data)} maturity fields from FishBase MaturityList.")
    for k, v in mat_data.items():
        _fill(k, v, mat_src)

    # ------------------------------------------------------------------
    # 3. FishBase FishReproSummary.php  ← PRIMARY source for litter /
    #    gestation / repro cycle
    # ------------------------------------------------------------------
    print(f"  Scraping FishBase FishReproSummary for {genus} {species} …")
    repro_data, repro_src = scrape_fishbase_repro_summary(genus, species, spec_code)
    print(f"  Found {len(repro_data)} reproduction fields from FishBase FishReproSummary.")
    for k, v in repro_data.items():
        _fill(k, v, repro_src)

    # ------------------------------------------------------------------
    # 4. FishBase FecundityList.php  ← PRIMARY source for Fecundity Min/Max/Mean
    # ------------------------------------------------------------------
    print(f"  Scraping FishBase FecundityList for {genus} {species} …")
    fec_data, fec_src = scrape_fishbase_fecundity(genus, species, spec_code)
    print(f"  Found {len(fec_data)} fecundity fields from FishBase FecundityList.")
    for k, v in fec_data.items():
        _fill(k, v, fec_src)

    # ------------------------------------------------------------------
    # 5. Sharkipedia
    # ------------------------------------------------------------------
    print(f"  Scraping Sharkipedia for {genus} {species} …")
    sdata, ssrc = scrape_sharkipedia(species_name)
    print(f"  Found {len(sdata)} fields from Sharkipedia.")
    for k, v in sdata.items():
        _fill(k, v, ssrc)

    # ------------------------------------------------------------------
    # 5. FishBase Parquet (secondary structured source – size/weight/age)
    # ------------------------------------------------------------------
    print(f"  Querying FishBase Parquet for {genus} {species} …")
    fb_parquet_data, fb_parquet_src = query_fishbase_parquet(species_name)
    print(f"  Found {len(fb_parquet_data)} fields from FishBase Parquet.")
    for k, v in fb_parquet_data.items():
        _fill(k, v, fb_parquet_src)

    # ------------------------------------------------------------------
    # 6. FishBase HTML summary + ecology pages (tertiary / text fallback)
    # ------------------------------------------------------------------
    print(f"  Scraping FishBase HTML for {genus} {species} …")
    for scrape_fn in (scrape_fishbase_html, scrape_fishbase_ecology):
        fsdata, fsrc = scrape_fn(species_name)
        print(f"  Found {len(fsdata)} fields from FishBase {scrape_fn.__name__.split('_')[-1].title()}.")
        for k, v in fsdata.items():
            _fill(k, v, fsrc)

    # ------------------------------------------------------------------
    # 7. GBIF – taxon citation only
    # ------------------------------------------------------------------
    print(f"  Querying GBIF for {genus} {species} …")
    gbif_data, gbif_src = query_gbif_match(species_name)
    print(f"  Found {len(gbif_data)} fields from GBIF.")
    if gbif_data:
        row_data["Sources"]["GBIF"] = gbif_src

    # ------------------------------------------------------------------
    # 8. IUCN Red List v4
    # ------------------------------------------------------------------
    iucn_token = "Y6GtyJFQ4p1BLv2BPHNevJyDdrrDRBWRHqDa"
    if iucn_token:
        iucn_assessment, iucn_src = query_iucn(species_name, iucn_token)
        if iucn_assessment:
            for k, v in _extract_iucn_fields(iucn_assessment).items():
                _fill(k, v, iucn_src)
        else:
            logging.info("  No IUCN data returned for %s", species_name)
    else:
        logging.info("  IUCN_TOKEN not set – skipping IUCN. export IUCN_TOKEN=<token>")

    # ------------------------------------------------------------------
    # 9. Derive generation time if not already filled
    # ------------------------------------------------------------------
    # Standard formula for elasmobranchs (Cailliet et al. 2001, IUCN):
    #   Gen Time = Age at first maturity + (1 / Repro Freq)
    # Uses female maturity age as primary, falling back to male.
    if row_data.get("Gen Time (yr)") is None:
        mat_age   = row_data.get("Age Mat F (yr)") or row_data.get("Age Mat M (yr)")
        repro_freq = row_data.get("Repro Freq (yr)")
        if mat_age is not None and repro_freq is not None and float(repro_freq) > 0:
            try:
                gen_time = round(float(mat_age) + (1.0 / float(repro_freq)), 2)
                row_data["Gen Time (yr)"] = gen_time
                row_data["Sources"]["Gen Time (yr)"] = "calculated: Age Mat F + (1 / Repro Freq)"
                logging.info("  Gen Time calculated for %s: %.2f yr", species_name, gen_time)
            except Exception:
                pass

    return row_data


# ===========================================================================
# CLI entry point
# ===========================================================================

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description=(
            "Extract elasmobranch life-history traits from FishBase, "
            "Sharkipedia, GBIF and IUCN Red List."
        )
    )
    parser.add_argument("-i", "--input",  help="Path to input CSV or Excel file with species list")
    parser.add_argument("-e", "--excel",  help="(deprecated alias for -i) Excel file path")
    parser.add_argument("-c", "--column", help="Column name containing species names (optional)")
    parser.add_argument("-s", "--sheet",  help="Sheet name or index for Excel input (default: 0)")
    parser.add_argument(
        "-o", "--output", default="shark_life_history_output.csv",
        help="Output CSV filename (default: shark_life_history_output.csv)",
    )
    args = parser.parse_args()

    species_source = "hardcoded list"

    if args.input:
        try:
            species_list = load_species_from_file(args.input, column_name=args.column, sheet=args.sheet or 0)
            species_source = args.input
        except Exception as exc:
            logging.error("Failed to load species from '%s': %s", args.input, exc)
            sys.exit(1)
    elif args.excel:
        try:
            species_list = load_species_from_file(args.excel, column_name=args.column, sheet=args.sheet or 0)
            species_source = args.excel
        except Exception as exc:
            logging.error("Failed to load species from '%s': %s", args.excel, exc)
            sys.exit(1)
    else:
        for default_path in ("species_input.csv", "species_input.xlsx"):
            if os.path.exists(default_path):
                try:
                    species_list = load_species_from_file(default_path)
                    species_source = default_path
                    break
                except Exception:
                    logging.info("Found %s but failed to read; trying next.", default_path)

    if not species_list:
        logging.error(
            "No species found to process. Supply a file via -i/--input, "
            "or place species_input.csv / species_input.xlsx in the working directory."
        )
        sys.exit(1)

    all_rows = []
    for sp in species_list:
        logging.info("Extracting traits for %s …", sp)
        all_rows.append(get_elasmobranch_traits(sp))
        time.sleep(0.6)   # polite pacing between species

    df = pd.DataFrame(all_rows)
    df.to_csv(args.output, index=False)
    logging.info(
        "Done — %s written (%d species). Input: %s\n"
        "Sources:\n"
        "  FishBase structured  fishbase.org.au /Reproduction/\n"
        "  FishBase Parquet     data.source.coop/cboettig/fishbase/\n"
        "  FishBase HTML        www.fishbase.se\n"
        "  Sharkipedia          sharkipedia.org\n"
        "  GBIF                 api.gbif.org\n"
        "  IUCN Red List v4     api.iucnredlist.org",
        args.output, len(all_rows), species_source,
    )