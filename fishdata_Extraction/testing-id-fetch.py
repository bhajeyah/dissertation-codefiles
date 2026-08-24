import csv
import re
import time
from urllib.parse import urljoin, urlparse, parse_qs

import requests
from bs4 import BeautifulSoup


FISHBASE_SEARCH_URL = "https://www.fishbase.org.au/Nomenclature/ScientificNameSearchList.php"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 academic research species ID resolver "
        "contact: your.email@example.com"
    )
}


def _get_row_value(row, *keys):
    for key in keys:
        if key in row and row[key] not in (None, ""):
            return str(row[key]).strip()
    return ""


def parse_species_row(row):
    """Extract the source row ID and scientific name from supported CSV layouts."""
    source_id = _get_row_value(row, "ID", "id", "source_id", "Source ID")

    genus = _get_row_value(row, "genus", "Genus")
    species = _get_row_value(row, "species", "Species")

    if genus and species:
        return source_id, genus, species

    scientific_name = _get_row_value(
        row,
        "Genus species",
        "Genus Species",
        "scientific_name",
        "Scientific name",
        "Scientific Name",
    )

    if scientific_name:
        parts = scientific_name.split()
        if len(parts) >= 2:
            return source_id, parts[0], parts[1]

    raise KeyError(
        "Input row must contain either genus/species columns or a combined Genus species column"
    )


def extract_fishbase_id_from_url(url):
    """
    Extracts FishBase species ID from URLs like:
    SpeciesSummary.php?id=751
    SpeciesSummary.php?ID=751
    SpeciesSummary.php?SpecCode=751
    """
    parsed = urlparse(url)
    query = parse_qs(parsed.query)

    possible_keys = ["id", "ID", "SpecCode", "speccode"]

    for key in possible_keys:
        if key in query and query[key]:
            value = query[key][0]
            if value.isdigit():
                return value

    return None


def extract_fishbase_id_from_html(html):
    """
    Fallback if FishBase does not redirect.
    Searches links in the returned result page for SpeciesSummary links.
    """
    soup = BeautifulSoup(html, "html.parser")

    for link in soup.find_all("a", href=True):
        href = link["href"]

        if "SpeciesSummary.php" in href or "summary" in href.lower():
            full_url = urljoin(FISHBASE_SEARCH_URL, href)
            species_id = extract_fishbase_id_from_url(full_url)

            if species_id:
                return species_id, full_url

    return None, None


def extract_species_summary_links(html, base_url):
    """Return SpeciesSummary candidate URLs found in FishBase HTML."""
    soup = BeautifulSoup(html, "html.parser")
    seen = set()

    for link in soup.find_all("a", href=True):
        href = link["href"]

        if "SpeciesSummary.php" not in href and "summary" not in href.lower():
            continue

        full_url = urljoin(base_url, href)
        if full_url in seen:
            continue

        seen.add(full_url)
        yield full_url


def extract_meta_refresh_url(html, base_url):
    """Return the URL from a FishBase meta refresh tag, if present."""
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


def resolve_species_summary_url(session, candidate_url):
    """Follow redirects from a SpeciesSummary candidate and return its ID."""
    response = session.get(candidate_url, allow_redirects=True, timeout=30)
    response.raise_for_status()

    final_url = response.url
    species_id = extract_fishbase_id_from_url(final_url)
    if species_id:
        return species_id, final_url

    species_id, found_url = extract_fishbase_id_from_html(response.text)
    if species_id:
        return species_id, found_url

    return None, final_url


def resolve_species_id(genus, species):
    """
    Tries to resolve a genus and species into a FishBase species ID.
    Uses the FishBase search page, follows the SpeciesSummary link it exposes,
    and extracts the ID from the final redirect URL or linked HTML.
    """

    session = requests.Session()
    session.headers.update(HEADERS)

    params = {
        "Genus": genus.strip(),
        "Species": species.strip()
    }

    response = session.get(
        FISHBASE_SEARCH_URL,
        params=params,
        allow_redirects=True,
        timeout=30
    )

    response.raise_for_status()

    final_url = response.url
    species_id = extract_fishbase_id_from_url(final_url)

    if species_id:
        return {
            "input_id": "",
            "input_genus": genus,
            "input_species": species,
            "fishbase_id": species_id,
            "resolved_url": final_url,
            "method": "redirect_url",
            "status": "resolved"
        }

    refresh_url = extract_meta_refresh_url(response.text, response.url)
    if refresh_url:
        try:
            species_id, found_url = resolve_species_summary_url(session, refresh_url)
        except Exception:
            species_id, found_url = None, refresh_url

        if species_id:
            return {
                "input_id": "",
                "input_genus": genus,
                "input_species": species,
                "fishbase_id": species_id,
                "resolved_url": found_url,
                "method": "meta_refresh_redirect",
                "status": "resolved"
            }

    for candidate_url in extract_species_summary_links(response.text, response.url):
        try:
            species_id, found_url = resolve_species_summary_url(session, candidate_url)
        except Exception:
            continue

        if species_id:
            return {
                "input_id": "",
                "input_genus": genus,
                "input_species": species,
                "fishbase_id": species_id,
                "resolved_url": found_url,
                "method": "summary_link_redirect",
                "status": "resolved"
            }

    species_id, found_url = extract_fishbase_id_from_html(response.text)

    if species_id:
        return {
            "input_id": "",
            "input_genus": genus,
            "input_species": species,
            "fishbase_id": species_id,
            "resolved_url": found_url,
            "method": "html_species_link",
            "status": "resolved"
        }

    return {
        "input_id": "",
        "input_genus": genus,
        "input_species": species,
        "fishbase_id": "",
        "resolved_url": final_url,
        "method": "",
        "status": "not_found"
    }


def resolve_species_file(input_csv, output_csv):
    rows = []

    with open(input_csv, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)

        for row in reader:
            source_id, genus, species = parse_species_row(row)

            prefix = f"[{source_id}] " if source_id else ""
            print(f"Resolving {prefix}{genus} {species}")

            try:
                result = resolve_species_id(genus, species)
                result["input_id"] = source_id
            except Exception as e:
                result = {
                    "input_id": source_id,
                    "input_genus": genus,
                    "input_species": species,
                    "fishbase_id": "",
                    "resolved_url": "",
                    "method": "",
                    "status": f"error: {e}"
                }

            rows.append(result)
            time.sleep(2)

    fieldnames = [
        "input_id",
        "input_genus",
        "input_species",
        "fishbase_id",
        "resolved_url",
        "method",
        "status"
    ]

    with open(output_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


if __name__ == "__main__":
    resolve_species_file(
        input_csv="species_input_template.csv",
        output_csv="fishbase_species_ids.csv"
    )