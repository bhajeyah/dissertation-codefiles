import re
import statistics
from urllib.parse import urljoin

from bs4 import BeautifulSoup


FISHBASE_BASE_URL = "https://www.fishbase.org.au"



def clean_text(value):
    return " ".join((value or "").replace("\xa0", " ").split())


def to_float(value):
    value = clean_text(value)

    if not value or value == "-":
        return None

    match = re.search(r"-?\d+(?:\.\d+)?", value)

    if not match:
        return None

    return float(match.group(0))


def parse_lm_cell(value):
    """
    Parses FishBase Lm cells such as:
    250.0 TL
    303.0 TL
    375.0 TL

    Returns:
    value_cm, length_type
    """

    value = clean_text(value)

    if not value:
        return None, None

    number = to_float(value)

    length_type = None
    match = re.search(r"\b(TL|FL|SL|BL|DW)\b", value, flags=re.IGNORECASE)

    if match:
        length_type = match.group(1).upper()

    return number, length_type


def choose_value(values, method="max"):
    values = [v for v in values if v is not None]

    if not values:
        return None

    if method == "min":
        return min(values)

    if method == "mean":
        return round(sum(values) / len(values), 3)

    if method == "median":
        return round(statistics.median(values), 3)

    return max(values)


def parse_fishbase_maturity_html(
    html,
    checked_only=True,
    chooser="max",
    require_tl=True,
    return_records=False
):
    """
    Extracts maturity values from a FishBase MaturityList.php HTML table.

    Returns these fields:
    Age Mat F (yr)
    Age Mat M (yr)
    Age Mat Min (yr)
    Age Mat Max (yr)
    Mat TL F (cm)
    Mat TL M (cm)
    Mat TL Min (cm)
    Mat TL Max (cm)

    Defaults:
    checked_only=True means only rows selected by FishBase checkboxes are used.
    chooser="max" means sex specific values use the largest recorded value.
    require_tl=True means Mat TL values only use rows labelled TL.
    """

    soup = BeautifulSoup(html, "html.parser")

    table = soup.find("table", id="dataTable") or soup.select_one("table.basic")

    if table is None:
        raise ValueError("Could not find the FishBase maturity table.")

    records = []

    for tr in table.select("tbody tr"):
        tds = tr.find_all("td")

        if len(tds) < 12:
            continue

        checkbox = tds[0].find("input", {"type": "checkbox"})
        checked = bool(checkbox and checkbox.has_attr("checked"))

        if checked_only and not checked:
            continue

        lm_cm, lm_type = parse_lm_cell(tds[1].get_text(" ", strip=True))

        sex_link = tds[9].find("a", href=True)

        if sex_link:
            sex = clean_text(sex_link.get_text(" ", strip=True)).lower()
            source_url = urljoin(FISHBASE_BASE_URL, sex_link["href"])
        else:
            sex = clean_text(tds[9].get_text(" ", strip=True)).lower()
            source_url = ""

        record = {
            "checked": checked,
            "lm_cm": lm_cm,
            "lm_type": lm_type,
            "length_min_cm": to_float(tds[2].get_text(" ", strip=True)),
            "length_max_cm": to_float(tds[4].get_text(" ", strip=True)),
            "age_min_y": to_float(tds[5].get_text(" ", strip=True)),
            "age_max_y": to_float(tds[7].get_text(" ", strip=True)),
            "tm_y": to_float(tds[8].get_text(" ", strip=True)),
            "sex": sex,
            "territory": clean_text(tds[10].get_text(" ", strip=True)),
            "locality": clean_text(tds[11].get_text(" ", strip=True)),
            "source_url": source_url,
        }

        records.append(record)

    def age_values_for_row(record):
        """
        tm is the direct FishBase maturity age column.
        Age range is only used as fallback or for global min and max.
        """

        values = []

        if record["tm_y"] is not None:
            values.append(record["tm_y"])

        if record["age_min_y"] is not None:
            values.append(record["age_min_y"])

        if record["age_max_y"] is not None:
            values.append(record["age_max_y"])

        return values

    def direct_age_value_for_row(record):
        """
        For sex specific Age Mat F and M, prefer tm.
        If tm is missing, use the age range values.
        """

        if record["tm_y"] is not None:
            return [record["tm_y"]]

        return [
            record["age_min_y"],
            record["age_max_y"],
        ]

    def direct_lm_value_for_row(record):
        """
        For sex specific Mat TL F and M, use the Lm column only.
        This avoids accidentally returning the upper range value as the main Lm.
        """

        if require_tl and record["lm_type"] != "TL":
            return []

        if record["lm_cm"] is None:
            return []

        return [record["lm_cm"]]

    def all_length_values_for_row(record):
        """
        For Mat TL Min and Max, use Lm plus the Length range columns.
        Only uses rows where the Lm type is TL when require_tl=True.
        """

        if require_tl and record["lm_type"] != "TL":
            return []

        return [
            record["lm_cm"],
            record["length_min_cm"],
            record["length_max_cm"],
        ]

    female_rows = [r for r in records if r["sex"] == "female"]
    male_rows = [r for r in records if r["sex"] == "male"]

    female_age_values = [
        value
        for record in female_rows
        for value in direct_age_value_for_row(record)
        if value is not None
    ]

    male_age_values = [
        value
        for record in male_rows
        for value in direct_age_value_for_row(record)
        if value is not None
    ]

    all_age_values = [
        value
        for record in records
        for value in age_values_for_row(record)
        if value is not None
    ]

    female_lm_values = [
        value
        for record in female_rows
        for value in direct_lm_value_for_row(record)
        if value is not None
    ]

    male_lm_values = [
        value
        for record in male_rows
        for value in direct_lm_value_for_row(record)
        if value is not None
    ]

    all_length_values = [
        value
        for record in records
        for value in all_length_values_for_row(record)
        if value is not None
    ]

    output = {
        "Age Mat F (yr)": choose_value(female_age_values, chooser),
        "Age Mat M (yr)": choose_value(male_age_values, chooser),
        "Age Mat Min (yr)": min(all_age_values) if all_age_values else None,
        "Age Mat Max (yr)": max(all_age_values) if all_age_values else None,
        "Mat TL F (cm)": choose_value(female_lm_values, chooser),
        "Mat TL M (cm)": choose_value(male_lm_values, chooser),
        "Mat TL Min (cm)": min(all_length_values) if all_length_values else None,
        "Mat TL Max (cm)": max(all_length_values) if all_length_values else None,
        "Records Used": len(records),
    }

    if return_records:
        output["records"] = records

    return output



def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="Extracts maturity values from a FishBase MaturityList.php HTML table."
    )
    parser.add_argument("input_html", help="Input HTML file containing the FishBase maturity table.")
    parser.add_argument(
        "--checked-only",
        action="store_true",
        help="Only use rows selected by FishBase checkboxes.",
    )
    parser.add_argument(
        "--chooser",
        choices=["max", "min", "mean", "median"],
        default="max",
        help="Method to choose values when multiple values are available (default: max).",
    )

    parser.add_argument(
        "--require-tl",
        action="store_true",
        help="Only use rows where the Lm type is TL (Total Length).",
    )  

    parser.add_argument(
        "--return-records",
        action="store_true",
        help="Return the individual records used for extraction.",
    )

    args = parser.parse_args()


