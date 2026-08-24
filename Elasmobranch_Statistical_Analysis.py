This script implements the Methods and Results reported in:

    Why Do Species Decline? Identifying the Ecological and Behavioural
    Drivers of Extinction Risk: A Comparative Trait-Based Analysis of
    Elasmobranch Vulnerability.

The analytical environment as stated in the report:

    Python 3.13.5
    NumPy 2.3.5
    SciPy 1.17.0
    statsmodels 0.14.6
    Matplotlib 3.10.8

openpyxl is used only to read the Excel workbook. All numerical analysis is
performed with NumPy, SciPy and statsmodels, and all figures are produced with
Matplotlib.

Usage
-----
    python Elasmobranch_Statistical_Analysis.py
    python Elasmobranch_Statistical_Analysis.py DATASET.xlsx OUTPUT_DIRECTORY

Default dataset
---------------
    Elasmobranch_Population_Dynamics_Analysis(2).xlsx

Main outputs
------------
    * CSV files reproducing Tables 2-5 and supplementary diagnostics
    * PNG and PDF versions of Figures 1-4
    * species-level coding and Leslie-matrix quality-control files
    * report_reconciliation.csv and analysis_validation.md
    * software_versions.txt

Analytical decisions used in the report
----------------------------------------------------------------
    1. Data Deficient species are excluded from inferential models.
    2. H1b uses litter size <2 offspring per reproductive cycle, not the older
       workbook flag based on annual reproductive output.
    3. H1d standardises generation time and log(maximum length) using the
       population standard deviation (denominator n), matching the report.
    4. H2c applies the deterministic primary-prey text rule documented below
       and verifies the result against Sheet 9 of the workbook.
    5. Logistic-regression confidence intervals are Wald 95% intervals.
    6. The ordinal sensitivity analysis uses a proportional-odds logit model.
    7. The female-only Leslie matrix applies adult fishing mortality as
       adult survival * exp(-F), while leaving fecundity and juvenile survival
       unchanged.
"""

from __future__ import annotations

import csv
import math
import platform
import re
import sys
import textwrap
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Iterable, Mapping, Sequence

import matplotlib
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import scipy
from scipy.stats import chi2, norm, spearmanr
import statsmodels
import statsmodels.api as sm
from statsmodels.miscmodels.ordinal_model import OrderedModel


# =============================================================================
# Reproducibility settings and paths
# =============================================================================

EXPECTED_VERSIONS = {
    "Python": "3.13.5",
    "NumPy": "2.3.5",
    "SciPy": "1.17.0",
    "statsmodels": "0.14.6",
    "Matplotlib": "3.10.8",
}

SCRIPT_PATH = Path(__file__).resolve()
SCRIPT_DIR = SCRIPT_PATH.parent
DEFAULT_DATASET = SCRIPT_DIR / "Elasmobranch_Population_Dynamics_Analysis(2).xlsx"
DEFAULT_OUTPUT_DIR = SCRIPT_DIR / "python_analysis_outputs"

BATOID_ORDERS = {
    "Myliobatiformes",
    "Rajiformes",
    "Rhinopristiformes",
    "Torpediniformes",
}

IUCN_SCORE = {"LC": 0, "NT": 1, "VU": 2, "EN": 3, "CR": 4}
THREATENED_CATEGORIES = {"VU", "EN", "CR"}
NON_THREATENED_CATEGORIES = {"LC", "NT"}
CATEGORY_ORDER = ["CR", "EN", "VU", "NT", "LC", "DD"]
CATEGORY_LABELS = {
    "CR": "Critically\nEndangered",
    "EN": "Endangered",
    "VU": "Vulnerable",
    "NT": "Near\nThreatened",
    "LC": "Least\nConcern",
    "DD": "Data\nDeficient",
}

# Exact deterministic H2c rule used to reproduce the report and Sheet 9.
PRIMARY_PISCIVORE_PATTERN = re.compile(
    r"^(?:"
    r"fishes?\b|"
    r"teleost\b|"
    r"salmonids?\b|"
    r"schooling\s+fishes?\b|"
    r"small\s+fishes?\b|"
    r"small\s+teleost\s+fishes?\b|"
    r"reef\s+fishes?\b|"
    r"benthic/reef\s+fishes?\b|"
    r"bony\s+fishes?\b|"
    r"deepwater\s+fishes?\b|"
    r"pelagic\s+and\s+demersal\s+fishes?\b"
    r")",
    flags=re.IGNORECASE,
)


# =============================================================================
# General helpers
# =============================================================================

def actual_versions() -> dict[str, str]:
    """Return the versions used in the current run."""
    return {
        "Python": platform.python_version(),
        "NumPy": np.__version__,
        "SciPy": scipy.__version__,
        "statsmodels": statsmodels.__version__,
        "Matplotlib": matplotlib.__version__,
        "openpyxl (Excel import only)": openpyxl.__version__,
    }


def verify_versions() -> list[str]:
    """Return warnings for any departure from the report's stated versions."""
    found = actual_versions()
    warnings: list[str] = []
    for package, expected in EXPECTED_VERSIONS.items():
        observed = found[package]
        if observed != expected:
            warnings.append(
                f"{package}: report specifies {expected}, but this run uses {observed}."
            )
    return warnings


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def as_float(value: Any) -> float | None:
    if is_blank(value):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def as_int(value: Any) -> int | None:
    number = as_float(value)
    return None if number is None else int(round(number))


def z_population(values: np.ndarray) -> np.ndarray:
    """Standardise using population SD (ddof=0), as required for H1d."""
    values = np.asarray(values, dtype=float)
    sigma = values.std(ddof=0)
    if not np.isfinite(sigma) or sigma == 0:
        raise ValueError("Cannot standardise a constant or invalid variable.")
    return (values - values.mean()) / sigma


def finite(value: Any) -> bool:
    try:
        return value is not None and bool(np.isfinite(float(value)))
    except (TypeError, ValueError):
        return False


def values_match(a: Any, b: Any, tolerance: float = 1e-12) -> bool:
    if not finite(a) and not finite(b):
        return True
    if finite(a) and finite(b):
        return abs(float(a) - float(b)) <= tolerance
    return False


def write_csv(path: Path, rows: Sequence[Mapping[str, Any]], fieldnames: Sequence[str] | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if fieldnames is None:
        if not rows:
            raise ValueError(f"Cannot infer field names for empty CSV: {path}")
        fieldnames = list(rows[0].keys())
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(fieldnames), extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({key: row.get(key, "") for key in fieldnames})


def format_number(value: Any, digits: int = 6) -> str:
    if not finite(value):
        return ""
    return f"{float(value):.{digits}f}"


def save_figure(fig: plt.Figure, output_dir: Path, stem: str) -> None:
    fig.savefig(output_dir / f"{stem}.png", dpi=320, bbox_inches="tight", facecolor="white")
    fig.savefig(output_dir / f"{stem}.pdf", bbox_inches="tight", facecolor="white")
    plt.close(fig)


def report_p_value(value: float | None) -> str:
    if value is None or not np.isfinite(value):
        return "-"
    if value < 0.0001:
        return "<0.0001"
    return f"{value:.3f}"


def read_rows(
    workbook: openpyxl.Workbook,
    sheet_name: str,
    start_row: int,
    columns: Mapping[str, int],
) -> list[dict[str, Any]]:
    """Read rows with a nonblank ID from a worksheet."""
    worksheet = workbook[sheet_name]
    records: list[dict[str, Any]] = []
    id_col = columns["id"]
    for row_number in range(start_row, worksheet.max_row + 1):
        record_id = worksheet.cell(row_number, id_col).value
        if is_blank(record_id):
            continue
        records.append(
            {name: worksheet.cell(row_number, column_number).value for name, column_number in columns.items()}
        )
    return records


def index_unique(records: Sequence[Mapping[str, Any]], key: str, label: str) -> dict[str, dict[str, Any]]:
    indexed: dict[str, dict[str, Any]] = {}
    for record in records:
        record_key = str(record[key]).strip()
        if record_key in indexed:
            raise ValueError(f"Duplicate {key} {record_key!r} in {label}.")
        indexed[record_key] = dict(record)
    return indexed


# =============================================================================
# Workbook import and variable construction
# =============================================================================

def load_analysis_data(dataset_path: Path) -> tuple[
    list[dict[str, Any]],
    list[dict[str, Any]],
    list[dict[str, Any]],
]:
    """Read the workbook and construct all variables used in the report.

    Returns
    -------
    analysis_data
        One record for each valid species row in the master sheet.
    audit_rows
        Species-level coding audit from Sheet 9.
    leslie_sheet_rows
        Retained Leslie results from Sheet 10 for numerical QC.
    """
    if not dataset_path.exists():
        raise FileNotFoundError(f"Dataset not found: {dataset_path}")

    # data_only=True reads the cached values retained in the supplied workbook.
    # Raw traits are nevertheless used wherever the report defines a new code.
    workbook = openpyxl.load_workbook(dataset_path, data_only=True, read_only=False)

    master = read_rows(
        workbook,
        "1_Master_Species_List",
        start_row=3,
        columns={
            "id": 1,
            "genus": 2,
            "species": 3,
            "common_name": 4,
            "family": 5,
            "order": 6,
            "iucn_current": 7,
            "year_current": 8,
            "iucn_prior": 9,
            "year_prior": 10,
            "population_trend": 11,
            "master_habitat": 13,
        },
    )

    life = read_rows(
        workbook,
        "2_LifeHistory_H1",
        start_row=4,
        columns={
            "id": 1,
            "scientific_name_life": 2,
            "female_maturity": 3,
            "litter_size": 5,
            "reproductive_frequency": 6,
            "maximum_length_cm": 7,
            "maximum_lifespan": 9,
            "generation_time": 10,
        },
    )

    # Diet breadth is calculated directly from the 12 Y/N/? prey-category cells
    # rather than relying on a cached Excel formula.
    trophic_worksheet = workbook["3_TrophicEcology_H2"]
    trophic: list[dict[str, Any]] = []
    for row_number in range(4, trophic_worksheet.max_row + 1):
        record_id = trophic_worksheet.cell(row_number, 1).value
        if is_blank(record_id):
            continue
        prey_entries = [trophic_worksheet.cell(row_number, column).value for column in range(5, 17)]
        any_recorded = any(not is_blank(value) for value in prey_entries)
        diet_breadth = (
            sum(str(value).strip().upper() == "Y" for value in prey_entries)
            if any_recorded
            else None
        )
        trophic.append(
            {
                "id": record_id,
                "scientific_name_trophic": trophic_worksheet.cell(row_number, 2).value,
                "trophic_level": trophic_worksheet.cell(row_number, 3).value,
                "diet_breadth": diet_breadth,
                "primary_prey": trophic_worksheet.cell(row_number, 20).value,
                "depth_zone": trophic_worksheet.cell(row_number, 21).value,
                "trophic_habitat": trophic_worksheet.cell(row_number, 23).value,
            }
        )

    pop_worksheet = workbook["4_PopDynamics_Params"]
    population: list[dict[str, Any]] = []
    for row_number in range(3, pop_worksheet.max_row + 1):
        record_id = pop_worksheet.cell(row_number, 1).value
        if is_blank(record_id):
            continue
        juvenile_survival = as_float(pop_worksheet.cell(row_number, 12).value)
        if juvenile_survival is None:
            mortality_used = as_float(pop_worksheet.cell(row_number, 8).value)
            if mortality_used is not None:
                juvenile_survival = round(math.exp(-mortality_used), 4)
        population.append(
            {
                "id": record_id,
                "scientific_name_pop": pop_worksheet.cell(row_number, 2).value,
                "fishing_mortality": pop_worksheet.cell(row_number, 10).value,
                "juvenile_survival": juvenile_survival,
                "adult_survival": pop_worksheet.cell(row_number, 13).value,
                "published_lambda": pop_worksheet.cell(row_number, 14).value,
            }
        )

    audit_rows = read_rows(
        workbook,
        "9_Hypothesis_Coding_Audit",
        start_row=5,
        columns={
            "id": 1,
            "audit_h1a": 8,
            "audit_h1b": 10,
            "audit_h1c": 12,
            "audit_h1d_binary": 14,
            "audit_h1e_partial": 15,
            "audit_h2a": 17,
            "audit_h2b": 19,
            "audit_h2c": 21,
            "audit_h2_syndrome": 24,
            "audit_h1_partial_syndrome": 25,
        },
    )

    leslie_sheet_rows = read_rows(
        workbook,
        "10_Leslie_Results",
        start_row=5,
        columns={
            "id": 1,
            "scientific_name": 2,
            "fishing_mortality_sheet": 11,
            "lambda_no_fishing_sheet": 12,
            "lambda_fishing_sheet": 15,
            "published_lambda_sheet": 18,
        },
    )

    life_by_id = index_unique(life, "id", "life-history sheet")
    trophic_by_id = index_unique(trophic, "id", "trophic sheet")
    pop_by_id = index_unique(population, "id", "population-dynamics sheet")

    analysis_data: list[dict[str, Any]] = []
    for source in master:
        record_id = str(source["id"]).strip()
        if record_id not in life_by_id or record_id not in trophic_by_id or record_id not in pop_by_id:
            raise ValueError(f"Species ID {record_id} is missing from one or more linked sheets.")

        record = dict(source)
        for linked in (life_by_id[record_id], trophic_by_id[record_id], pop_by_id[record_id]):
            record.update({key: value for key, value in linked.items() if key != "id"})

        # Numeric coercion.
        for key in (
            "year_current",
            "year_prior",
            "female_maturity",
            "litter_size",
            "reproductive_frequency",
            "maximum_length_cm",
            "maximum_lifespan",
            "generation_time",
            "trophic_level",
            "diet_breadth",
            "fishing_mortality",
            "juvenile_survival",
            "adult_survival",
            "published_lambda",
        ):
            record[key] = as_float(record.get(key))

        record["scientific_name"] = f"{record['genus']} {record['species']}"
        record["lineage"] = "Batoid" if record["order"] in BATOID_ORDERS else "Shark"
        record["threatened"] = (
            1
            if record["iucn_current"] in THREATENED_CATEGORIES
            else 0
            if record["iucn_current"] in NON_THREATENED_CATEGORIES
            else None
        )
        record["threat_score"] = IUCN_SCORE.get(record["iucn_current"])
        record["current_score"] = IUCN_SCORE.get(record["iucn_current"])
        record["prior_score"] = IUCN_SCORE.get(record["iucn_prior"])

        # H1 coding exactly as stated in the report.
        record["h1a_late_maturity"] = (
            None if record["female_maturity"] is None else int(record["female_maturity"] > 15)
        )
        record["h1b_litter_below_2"] = (
            None if record["litter_size"] is None else int(record["litter_size"] < 2)
        )
        record["h1c_length_above_200"] = (
            None if record["maximum_length_cm"] is None else int(record["maximum_length_cm"] > 200)
        )
        record["h1d_generation_above_20"] = (
            None if record["generation_time"] is None else int(record["generation_time"] > 20)
        )

        # H2 coding exactly as stated in the report.
        record["h2a_trophic_above_4"] = (
            None if record["trophic_level"] is None else int(record["trophic_level"] > 4.0)
        )
        record["h2b_diet_breadth_3_or_less"] = (
            None if record["diet_breadth"] is None else int(record["diet_breadth"] <= 3)
        )
        record["h2c_primary_piscivore"] = (
            None
            if is_blank(record["primary_prey"])
            else int(bool(PRIMARY_PISCIVORE_PATTERN.search(str(record["primary_prey"]).strip())))
        )

        partial_values = [
            record["h1a_late_maturity"],
            record["h1c_length_above_200"],
            record["h1d_generation_above_20"],
        ]
        record["h1e_partial_count"] = (
            None if any(value is None for value in partial_values) else int(sum(partial_values))
        )
        record["h1_partial_syndrome"] = (
            None
            if record["h1e_partial_count"] is None
            else int(record["h1e_partial_count"] >= 2)
        )
        record["h2_apex_specialist_syndrome"] = (
            None
            if record["h2a_trophic_above_4"] is None
            or record["h2b_diet_breadth_3_or_less"] is None
            else int(record["h2a_trophic_above_4"] * record["h2b_diet_breadth_3_or_less"])
        )
        analysis_data.append(record)

    # Structural checks on the valid rows.
    if len(analysis_data) != 236:
        raise ValueError(f"Expected 236 valid species rows; found {len(analysis_data)}.")
    if len({record["family"] for record in analysis_data}) != 45:
        raise ValueError("Expected 45 families.")
    if len({record["order"] for record in analysis_data}) != 12:
        raise ValueError("Expected 12 orders.")
    if len({record["id"] for record in analysis_data}) != len(analysis_data):
        raise ValueError("Duplicate species IDs detected in the master list.")

    return analysis_data, audit_rows, leslie_sheet_rows


# =============================================================================
# Statistical helpers
# =============================================================================

def complete_records(
    records: Sequence[Mapping[str, Any]],
    variables: Sequence[str],
) -> list[dict[str, Any]]:
    return [
        dict(record)
        for record in records
        if all(record.get(variable) is not None and finite(record.get(variable)) for variable in variables)
    ]


def fit_binary_logit(
    records: Sequence[Mapping[str, Any]],
    predictors: Sequence[str],
) -> tuple[Any, list[dict[str, Any]], list[str]]:
    selected = complete_records(records, ["threatened", *predictors])
    if not selected:
        raise ValueError(f"No complete cases for predictors: {predictors}")
    y = np.asarray([record["threatened"] for record in selected], dtype=float)
    x = np.column_stack(
        [np.asarray([record[predictor] for record in selected], dtype=float) for predictor in predictors]
    )
    x = sm.add_constant(x, prepend=True, has_constant="add")
    names = ["const", *predictors]
    model = sm.Logit(y, x).fit(disp=False, maxiter=1000)
    return model, selected, names


def binary_term_result(
    model: Any,
    term_index: int,
    term: str,
    test: str,
    predictor: str,
    inference: str,
) -> dict[str, Any]:
    beta = float(model.params[term_index])
    standard_error = float(model.bse[term_index])
    z_critical = float(norm.ppf(0.975))
    return {
        "test": test,
        "predictor": predictor,
        "term": term,
        "n": int(model.nobs),
        "beta": beta,
        "standard_error": standard_error,
        "odds_ratio": math.exp(beta),
        "ci_low": math.exp(beta - z_critical * standard_error),
        "ci_high": math.exp(beta + z_critical * standard_error),
        "p_value": float(model.pvalues[term_index]),
        "AIC": float(model.aic),
        "McFadden_R2": float(1.0 - model.llf / model.llnull),
        "inference": inference,
    }


def fit_simple_binary(
    records: Sequence[Mapping[str, Any]],
    variable: str,
    test: str,
    predictor_label: str,
    inference: str,
) -> tuple[Any, list[dict[str, Any]], dict[str, Any]]:
    model, selected, names = fit_binary_logit(records, [variable])
    result = binary_term_result(
        model,
        term_index=1,
        term=names[1],
        test=test,
        predictor=predictor_label,
        inference=inference,
    )
    return model, selected, result


def fit_ordered_logit(
    records: Sequence[Mapping[str, Any]],
    predictors: Sequence[str],
) -> tuple[Any, list[dict[str, Any]]]:
    selected = complete_records(records, ["threat_score", *predictors])
    y = np.asarray([record["threat_score"] for record in selected], dtype=int)
    x = np.column_stack(
        [np.asarray([record[predictor] for record in selected], dtype=float) for predictor in predictors]
    )
    model = OrderedModel(y, x, distr="logit")
    result = model.fit(method="bfgs", disp=False, maxiter=2000)
    if not bool(result.mle_retvals.get("converged", True)):
        raise RuntimeError(f"Ordered-logit model did not converge: {predictors}")
    return result, selected


def ordinal_term_result(
    model: Any,
    term_index: int,
    term: str,
    test: str,
    predictor: str,
    n: int,
) -> dict[str, Any]:
    beta = float(model.params[term_index])
    standard_error = float(model.bse[term_index])
    z_critical = float(norm.ppf(0.975))
    return {
        "test": test,
        "predictor": predictor,
        "term": term,
        "n": n,
        "beta": beta,
        "standard_error": standard_error,
        "proportional_odds_ratio": math.exp(beta),
        "ci_low": math.exp(beta - z_critical * standard_error),
        "ci_high": math.exp(beta + z_critical * standard_error),
        "p_value": float(model.pvalues[term_index]),
        "AIC": float(model.aic),
    }


def trait_summary(values: Sequence[float], total_data_sufficient: int) -> dict[str, Any]:
    array = np.asarray(values, dtype=float)
    return {
        "n": int(array.size),
        "missing": int(total_data_sufficient - array.size),
        "mean": float(array.mean()),
        "SD": float(array.std(ddof=1)),
        "median": float(np.median(array)),
        "minimum": float(array.min()),
        "maximum": float(array.max()),
        "range": f"{array.min():.2f}-{array.max():.2f}",
    }


# =============================================================================
# Main analysis
# =============================================================================

def run_analysis(dataset_path: Path, output_dir: Path) -> dict[str, Any]:
    output_dir.mkdir(parents=True, exist_ok=True)

    version_warnings = verify_versions()
    versions = actual_versions()
    with (output_dir / "software_versions.txt").open("w", encoding="utf-8") as handle:
        handle.write("SOFTWARE VERSIONS USED\n")
        handle.write("======================\n")
        for package, version in versions.items():
            handle.write(f"{package}: {version}\n")
        if version_warnings:
            handle.write("\nVERSION WARNINGS\n")
            for warning in version_warnings:
                handle.write(f"- {warning}\n")
        else:
            handle.write("\nAll analytical package versions match the dissertation.\n")

    data, audit_rows, leslie_sheet_rows = load_analysis_data(dataset_path)
    data_by_id = {str(record["id"]): record for record in data}

    # -------------------------------------------------------------------------
    # Coding QC against Sheet 9
    # -------------------------------------------------------------------------
    audit_pairs = {
        "H1a": ("h1a_late_maturity", "audit_h1a"),
        "H1b": ("h1b_litter_below_2", "audit_h1b"),
        "H1c": ("h1c_length_above_200", "audit_h1c"),
        "H1d_binary": ("h1d_generation_above_20", "audit_h1d_binary"),
        "H1e_partial": ("h1e_partial_count", "audit_h1e_partial"),
        "H2a": ("h2a_trophic_above_4", "audit_h2a"),
        "H2b": ("h2b_diet_breadth_3_or_less", "audit_h2b"),
        "H2c": ("h2c_primary_piscivore", "audit_h2c"),
        "H2_syndrome": ("h2_apex_specialist_syndrome", "audit_h2_syndrome"),
        "H1_partial_syndrome": ("h1_partial_syndrome", "audit_h1_partial_syndrome"),
    }
    coding_qc: list[dict[str, Any]] = []
    coding_mismatches: list[dict[str, Any]] = []
    for label, (computed_name, audit_name) in audit_pairs.items():
        matches = 0
        for audit in audit_rows:
            record_id = str(audit["id"])
            computed_value = data_by_id[record_id].get(computed_name)
            audit_value = as_float(audit.get(audit_name))
            if values_match(computed_value, audit_value):
                matches += 1
            else:
                coding_mismatches.append(
                    {
                        "id": record_id,
                        "variable": label,
                        "computed": computed_value,
                        "sheet9": audit_value,
                    }
                )
        coding_qc.append(
            {
                "variable": label,
                "compared_rows": len(audit_rows),
                "matching_rows": matches,
                "mismatches": len(audit_rows) - matches,
            }
        )
    write_csv(output_dir / "coding_qc_against_sheet9.csv", coding_qc)
    if coding_mismatches:
        write_csv(output_dir / "coding_qc_mismatches.csv", coding_mismatches)
        raise RuntimeError("Species-level coding does not match Sheet 9; see QC outputs.")

    # -------------------------------------------------------------------------
    # Dataset composition and descriptive summaries
    # -------------------------------------------------------------------------
    category_counts = Counter(record["iucn_current"] for record in data)
    category_summary = [
        {
            "iucn_category": category,
            "category_label": CATEGORY_LABELS[category].replace("\n", " "),
            "species": category_counts.get(category, 0),
            "percentage": 100.0 * category_counts.get(category, 0) / len(data),
        }
        for category in CATEGORY_ORDER
    ]
    write_csv(output_dir / "table_iucn_category_summary.csv", category_summary)

    order_groups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for record in data:
        order_groups[(record["order"], record["lineage"])].append(record)
    order_summary: list[dict[str, Any]] = []
    for (order, lineage), records in order_groups.items():
        threatened_count = sum(record["threatened"] == 1 for record in records)
        order_summary.append(
            {
                "order": order,
                "lineage": lineage,
                "species": len(records),
                "families": len({record["family"] for record in records}),
                "threatened": threatened_count,
                "threatened_percentage": 100.0 * threatened_count / len(records),
            }
        )
    order_summary.sort(key=lambda row: (-int(row["species"]), str(row["order"])))
    order_summary.append(
        {
            "order": "Total",
            "lineage": "All",
            "species": len(data),
            "families": len({record["family"] for record in data}),
            "threatened": sum(record["threatened"] == 1 for record in data),
            "threatened_percentage": 100.0 * sum(record["threatened"] == 1 for record in data) / len(data),
        }
    )
    write_csv(output_dir / "table2_taxonomic_composition_by_order.csv", order_summary)

    data_sufficient = [record for record in data if record["threatened"] is not None]
    trait_specs = [
        ("Female maturity age (years)", "female_maturity"),
        ("Litter size (offspring/cycle)", "litter_size"),
        ("Maximum total length (cm)", "maximum_length_cm"),
        ("Generation time (years)", "generation_time"),
        ("Trophic level", "trophic_level"),
        ("Diet breadth (prey categories)", "diet_breadth"),
    ]
    trait_descriptives: list[dict[str, Any]] = []
    for label, variable in trait_specs:
        values = [float(record[variable]) for record in data_sufficient if record[variable] is not None]
        row = {"trait": label, **trait_summary(values, len(data_sufficient))}
        trait_descriptives.append(row)
    write_csv(output_dir / "table3_trait_descriptive_statistics.csv", trait_descriptives)

    population_trend_summary = [
        {"population_trend": label, "species": sum(record["population_trend"] == label for record in data)}
        for label in ("Decreasing", "Stable", "Unknown")
    ]
    write_csv(output_dir / "population_trend_summary.csv", population_trend_summary)

    transition_data = [
        record for record in data if record["current_score"] is not None and record["prior_score"] is not None
    ]
    transition_summary = [
        {
            "comparison": "Higher current threat score",
            "species": sum(record["current_score"] > record["prior_score"] for record in transition_data),
        },
        {
            "comparison": "Unchanged",
            "species": sum(record["current_score"] == record["prior_score"] for record in transition_data),
        },
        {
            "comparison": "Lower current threat score",
            "species": sum(record["current_score"] < record["prior_score"] for record in transition_data),
        },
    ]
    for row in transition_summary:
        row["percentage"] = 100.0 * row["species"] / len(transition_data)
    write_csv(output_dir / "iucn_current_prior_transition_summary.csv", transition_summary)

    # -------------------------------------------------------------------------
    # Binary logistic regressions
    # -------------------------------------------------------------------------
    h1a_model, h1a_cases, h1a_result = fit_simple_binary(
        data,
        "h1a_late_maturity",
        "H1a",
        "Female maturity >15 years",
        "Not supported",
    )
    h1c_model, h1c_cases, h1c_result = fit_simple_binary(
        data,
        "h1c_length_above_200",
        "H1c",
        "Maximum length >200 cm",
        "Supported",
    )
    h1e_model, h1e_cases, h1e_result = fit_simple_binary(
        data,
        "h1e_partial_count",
        "H1e",
        "Partial slow-trait count",
        "Positive; specified four-trait H1e not supported",
    )
    h2a_model, h2a_cases, h2a_result = fit_simple_binary(
        data,
        "h2a_trophic_above_4",
        "H2a",
        "Trophic level >4.0",
        "Not supported",
    )
    h2b_model, h2b_cases, h2b_result = fit_simple_binary(
        data,
        "h2b_diet_breadth_3_or_less",
        "H2b",
        "Diet breadth <=3",
        "Not supported",
    )
    h2c_model, h2c_cases, h2c_result = fit_simple_binary(
        data,
        "h2c_primary_piscivore",
        "H2c",
        "Primary piscivore",
        "Not supported",
    )

    h1b_complete = complete_records(data, ["threatened", "litter_size"])
    h1b_exposed = sum(record["litter_size"] < 2 for record in h1b_complete)
    h1b_result = {
        "test": "H1b",
        "predictor": "Litter size <2",
        "term": "h1b_litter_below_2",
        "n": len(h1b_complete),
        "beta": None,
        "standard_error": None,
        "odds_ratio": None,
        "ci_low": None,
        "ci_high": None,
        "p_value": None,
        "AIC": None,
        "McFadden_R2": None,
        "inference": "Not estimable: zero exposed species",
    }
    if len(h1b_complete) != 74 or h1b_exposed != 0:
        raise RuntimeError("H1b sample structure does not match the report.")

    # H1d: population-standardised generation time and log maximum length.
    h1d_cases = complete_records(data, ["threatened", "generation_time", "maximum_length_cm"])
    h1d_y = np.asarray([record["threatened"] for record in h1d_cases], dtype=float)
    h1d_generation_raw = np.asarray([record["generation_time"] for record in h1d_cases], dtype=float)
    h1d_log_length_raw = np.log(
        np.asarray([record["maximum_length_cm"] for record in h1d_cases], dtype=float)
    )
    h1d_generation_z = z_population(h1d_generation_raw)
    h1d_log_length_z = z_population(h1d_log_length_raw)
    h1d_x = sm.add_constant(
        np.column_stack([h1d_generation_z, h1d_log_length_z]),
        prepend=True,
        has_constant="add",
    )
    h1d_model = sm.Logit(h1d_y, h1d_x).fit(disp=False, maxiter=1000)
    h1d_generation_result = binary_term_result(
        h1d_model,
        1,
        "generation_time_z",
        "H1d",
        "Generation time, per population SD, adjusted for size",
        "Not supported",
    )
    h1d_size_result = binary_term_result(
        h1d_model,
        2,
        "log_maximum_length_z",
        "H1d size",
        "Log maximum length, per population SD",
        "Positive size effect",
    )
    h1d_correlation = float(np.corrcoef(h1d_generation_z, h1d_log_length_z)[0, 1])
    h1d_vif = float(1.0 / (1.0 - h1d_correlation**2))
    h1d_lr_statistic = float(h1d_model.llr)
    h1d_lr_p = float(chi2.sf(h1d_lr_statistic, df=2))
    h1d_diagnostics = [
        {
            "n": len(h1d_cases),
            "Pearson_r": h1d_correlation,
            "VIF_each_predictor": h1d_vif,
            "likelihood_ratio_statistic": h1d_lr_statistic,
            "likelihood_ratio_df": 2,
            "likelihood_ratio_p": h1d_lr_p,
        }
    ]
    write_csv(output_dir / "h1d_model_diagnostics.csv", h1d_diagnostics)

    # H1e shared-case AIC comparison.
    h1_shared = complete_records(
        data,
        [
            "threatened",
            "h1a_late_maturity",
            "h1c_length_above_200",
            "h1d_generation_above_20",
            "h1e_partial_count",
        ],
    )
    shared_model_specs = [
        ("Female maturity >15 years", "h1a_late_maturity"),
        ("Maximum length >200 cm", "h1c_length_above_200"),
        ("Generation time >20 years", "h1d_generation_above_20"),
        ("Partial slow-trait count", "h1e_partial_count"),
    ]
    h1_shared_aic: list[dict[str, Any]] = []
    for label, predictor in shared_model_specs:
        model, _, _ = fit_binary_logit(h1_shared, [predictor])
        h1_shared_aic.append({"model": label, "n": int(model.nobs), "AIC": float(model.aic)})
    h1_shared_aic.sort(key=lambda row: float(row["AIC"]))
    minimum_aic = float(h1_shared_aic[0]["AIC"])
    for row in h1_shared_aic:
        row["delta_AIC"] = float(row["AIC"]) - minimum_aic
    write_csv(output_dir / "h1e_shared_case_aic_comparison.csv", h1_shared_aic)

    # H2e interaction model.
    h2e_cases = complete_records(
        data, ["threatened", "h2a_trophic_above_4", "h2b_diet_breadth_3_or_less"]
    )
    h2e_y = np.asarray([record["threatened"] for record in h2e_cases], dtype=float)
    h2e_trophic = np.asarray([record["h2a_trophic_above_4"] for record in h2e_cases], dtype=float)
    h2e_specialist = np.asarray(
        [record["h2b_diet_breadth_3_or_less"] for record in h2e_cases], dtype=float
    )
    h2e_interaction = h2e_trophic * h2e_specialist
    h2e_x = sm.add_constant(
        np.column_stack([h2e_trophic, h2e_specialist, h2e_interaction]),
        prepend=True,
        has_constant="add",
    )
    h2e_model = sm.Logit(h2e_y, h2e_x).fit(disp=False, maxiter=1000)
    h2e_main_trophic_result = binary_term_result(
        h2e_model,
        1,
        "h2a_trophic_above_4",
        "H2e main effect",
        "High trophic level main effect",
        "Positive within interaction model",
    )
    h2e_main_specialist_result = binary_term_result(
        h2e_model,
        2,
        "h2b_diet_breadth_3_or_less",
        "H2e main effect",
        "Dietary-specialist main effect",
        "Positive within interaction model",
    )
    h2e_interaction_result = binary_term_result(
        h2e_model,
        3,
        "h2a_trophic_above_4:h2b_diet_breadth_3_or_less",
        "H2e",
        "High trophic level x specialist interaction",
        "Opposite to joint prediction",
    )
    h2e_joint_n = int(h2e_interaction.sum())
    h2e_cross_classification: list[dict[str, Any]] = []
    for trophic_flag in (0, 1):
        for specialist_flag in (0, 1):
            group = [
                record
                for record in h2e_cases
                if record["h2a_trophic_above_4"] == trophic_flag
                and record["h2b_diet_breadth_3_or_less"] == specialist_flag
            ]
            threatened_count = sum(record["threatened"] == 1 for record in group)
            h2e_cross_classification.append(
                {
                    "h2a_trophic_above_4": trophic_flag,
                    "h2b_diet_breadth_3_or_less": specialist_flag,
                    "threatened": threatened_count,
                    "n": len(group),
                    "threatened_percentage": 100.0 * threatened_count / len(group),
                }
            )
    write_csv(output_dir / "h2e_cross_classification.csv", h2e_cross_classification)

    h2d_result = {
        "test": "H2d",
        "predictor": "Quantified niche breadth",
        "term": None,
        "n": None,
        "beta": None,
        "standard_error": None,
        "odds_ratio": None,
        "ci_low": None,
        "ci_high": None,
        "p_value": None,
        "AIC": None,
        "McFadden_R2": None,
        "inference": "Not testable",
    }

    # H3: inspect sparse cross-classification but do not fit the interaction.
    h3_cases = complete_records(
        data, ["threatened", "h1_partial_syndrome", "h2_apex_specialist_syndrome"]
    )
    h3_cross: list[dict[str, Any]] = []
    for h1_flag in (0, 1):
        for h2_flag in (0, 1):
            group = [
                record
                for record in h3_cases
                if record["h1_partial_syndrome"] == h1_flag
                and record["h2_apex_specialist_syndrome"] == h2_flag
            ]
            h3_cross.append(
                {
                    "h1_partial_syndrome": h1_flag,
                    "h2_apex_specialist_syndrome": h2_flag,
                    "n": len(group),
                    "threatened": sum(record["threatened"] == 1 for record in group),
                }
            )
    write_csv(output_dir / "h3_cross_classification.csv", h3_cross)
    h3_h2_cases = sum(record["h2_apex_specialist_syndrome"] == 1 for record in h3_cases)
    h3_result = {
        "test": "H3",
        "predictor": "Partial H1 x H2 syndrome interaction",
        "term": None,
        "n": len(h3_cases),
        "beta": None,
        "standard_error": None,
        "odds_ratio": None,
        "ci_low": None,
        "ci_high": None,
        "p_value": None,
        "AIC": None,
        "McFadden_R2": None,
        "inference": "Not fitted: sparse cells",
    }
    if len(h3_cases) != 54 or h3_h2_cases != 3:
        raise RuntimeError("H3 sparse-cell structure does not match the report.")

    full_binary_results = [
        h1a_result,
        h1b_result,
        h1c_result,
        h1d_generation_result,
        h1d_size_result,
        h1e_result,
        h2a_result,
        h2b_result,
        h2c_result,
        h2d_result,
        h2e_main_trophic_result,
        h2e_main_specialist_result,
        h2e_interaction_result,
        h3_result,
    ]
    binary_fields = [
        "test",
        "predictor",
        "term",
        "n",
        "beta",
        "standard_error",
        "odds_ratio",
        "ci_low",
        "ci_high",
        "p_value",
        "AIC",
        "McFadden_R2",
        "inference",
    ]
    write_csv(output_dir / "all_binary_logistic_model_results.csv", full_binary_results, binary_fields)

    table4_source = [
        h1a_result,
        h1b_result,
        h1c_result,
        h1d_generation_result,
        h1d_size_result,
        h1e_result,
        h2a_result,
        h2b_result,
        h2c_result,
        h2d_result,
        h2e_interaction_result,
        h3_result,
    ]
    table4_results: list[dict[str, Any]] = []
    for result in table4_source:
        test = result["test"]
        n_value = result["n"]
        if test == "H1b":
            n_report = f"{n_value}; 0 exposed"
        elif test == "H2e":
            n_report = f"{n_value}; {h2e_joint_n} joint"
        elif test == "H3":
            n_report = f"{n_value}; {h3_h2_cases} H2 cases"
        else:
            n_report = "-" if n_value is None else str(n_value)
        if result["odds_ratio"] is None:
            odds_report = "-"
        else:
            odds_report = (
                f"{result['odds_ratio']:.2f} "
                f"({result['ci_low']:.2f}-{result['ci_high']:.2f})"
            )
        table4_results.append(
            {
                "test": test,
                "predictor": result["predictor"],
                "n": n_report,
                "OR_95CI": odds_report,
                "p": report_p_value(result["p_value"]),
                "inference": result["inference"],
            }
        )
    write_csv(output_dir / "table4_logistic_regression_results.csv", table4_results)

    # -------------------------------------------------------------------------
    # Proportional-odds ordinal sensitivity analyses
    # -------------------------------------------------------------------------
    ordinal_results: list[dict[str, Any]] = []
    ordinal_simple_specs = [
        ("H1a", "h1a_late_maturity", "Female maturity >15 years"),
        ("H1c", "h1c_length_above_200", "Maximum length >200 cm"),
        ("H1e", "h1e_partial_count", "Partial slow-trait count"),
        ("H2a", "h2a_trophic_above_4", "Trophic level >4.0"),
        ("H2b", "h2b_diet_breadth_3_or_less", "Diet breadth <=3"),
        ("H2c", "h2c_primary_piscivore", "Primary piscivore"),
    ]
    ordinal_models: dict[str, Any] = {}
    for test, predictor, label in ordinal_simple_specs:
        model, selected = fit_ordered_logit(data, [predictor])
        ordinal_models[test] = model
        ordinal_results.append(
            ordinal_term_result(model, 0, predictor, test, label, len(selected))
        )

    # H1d ordinal model uses the same population standardisation as the binary model.
    ordinal_h1d_records = complete_records(data, ["threat_score", "generation_time", "maximum_length_cm"])
    ordinal_h1d_generation = np.asarray(
        [record["generation_time"] for record in ordinal_h1d_records], dtype=float
    )
    ordinal_h1d_log_length = np.log(
        np.asarray([record["maximum_length_cm"] for record in ordinal_h1d_records], dtype=float)
    )
    ordinal_h1d_x = np.column_stack(
        [z_population(ordinal_h1d_generation), z_population(ordinal_h1d_log_length)]
    )
    ordinal_h1d_y = np.asarray([record["threat_score"] for record in ordinal_h1d_records], dtype=int)
    ordinal_h1d_model = OrderedModel(ordinal_h1d_y, ordinal_h1d_x, distr="logit").fit(
        method="bfgs", disp=False, maxiter=2000
    )
    ordinal_results.append(
        ordinal_term_result(
            ordinal_h1d_model,
            0,
            "generation_time_z",
            "H1d",
            "Generation time, per population SD, adjusted for size",
            len(ordinal_h1d_records),
        )
    )
    ordinal_results.append(
        ordinal_term_result(
            ordinal_h1d_model,
            1,
            "log_maximum_length_z",
            "H1d size",
            "Log maximum length, per population SD",
            len(ordinal_h1d_records),
        )
    )

    ordinal_h2e_records = complete_records(
        data, ["threat_score", "h2a_trophic_above_4", "h2b_diet_breadth_3_or_less"]
    )
    ordinal_h2e_a = np.asarray(
        [record["h2a_trophic_above_4"] for record in ordinal_h2e_records], dtype=float
    )
    ordinal_h2e_b = np.asarray(
        [record["h2b_diet_breadth_3_or_less"] for record in ordinal_h2e_records], dtype=float
    )
    ordinal_h2e_x = np.column_stack([ordinal_h2e_a, ordinal_h2e_b, ordinal_h2e_a * ordinal_h2e_b])
    ordinal_h2e_y = np.asarray([record["threat_score"] for record in ordinal_h2e_records], dtype=int)
    ordinal_h2e_model = OrderedModel(ordinal_h2e_y, ordinal_h2e_x, distr="logit").fit(
        method="bfgs", disp=False, maxiter=2000
    )
    ordinal_results.extend(
        [
            ordinal_term_result(
                ordinal_h2e_model,
                0,
                "h2a_trophic_above_4",
                "H2e main effect",
                "High trophic level main effect",
                len(ordinal_h2e_records),
            ),
            ordinal_term_result(
                ordinal_h2e_model,
                1,
                "h2b_diet_breadth_3_or_less",
                "H2e main effect",
                "Dietary-specialist main effect",
                len(ordinal_h2e_records),
            ),
            ordinal_term_result(
                ordinal_h2e_model,
                2,
                "h2a_trophic_above_4:h2b_diet_breadth_3_or_less",
                "H2e",
                "High trophic level x specialist interaction",
                len(ordinal_h2e_records),
            ),
        ]
    )
    write_csv(output_dir / "ordinal_logistic_sensitivity_results.csv", ordinal_results)

    # -------------------------------------------------------------------------
    # Female-only Leslie matrices
    # -------------------------------------------------------------------------
    def leslie_lambda(
        female_maturity: float,
        female_offspring: float,
        maximum_lifespan: float,
        juvenile_survival: float,
        adult_survival: float,
        fishing_mortality: float | None = None,
        apply_fishing: bool = False,
    ) -> float:
        max_age = int(round(maximum_lifespan))
        maturity_age = int(math.ceil(female_maturity))
        if maturity_age > max_age:
            raise ValueError("Female maturity exceeds maximum lifespan.")
        n_age_classes = max_age + 1
        matrix_a = np.zeros((n_age_classes, n_age_classes), dtype=float)
        matrix_a[0, maturity_age:] = female_offspring
        adult_survival_used = adult_survival
        if apply_fishing and fishing_mortality is not None:
            adult_survival_used = adult_survival * math.exp(-fishing_mortality)
        for age in range(max_age):
            transition = juvenile_survival if age < maturity_age else adult_survival_used
            matrix_a[age + 1, age] = transition
        return float(np.max(np.abs(np.linalg.eigvals(matrix_a))))

    leslie_inputs = complete_records(
        data,
        [
            "female_maturity",
            "litter_size",
            "reproductive_frequency",
            "maximum_lifespan",
            "juvenile_survival",
            "adult_survival",
        ],
    )
    leslie_results: list[dict[str, Any]] = []
    for record in leslie_inputs:
        annual_output = record["litter_size"] * record["reproductive_frequency"]
        female_offspring = 0.5 * annual_output
        lambda_no_fishing = leslie_lambda(
            record["female_maturity"],
            female_offspring,
            record["maximum_lifespan"],
            record["juvenile_survival"],
            record["adult_survival"],
            record["fishing_mortality"],
            apply_fishing=False,
        )
        lambda_fishing = (
            None
            if record["fishing_mortality"] is None
            else leslie_lambda(
                record["female_maturity"],
                female_offspring,
                record["maximum_lifespan"],
                record["juvenile_survival"],
                record["adult_survival"],
                record["fishing_mortality"],
                apply_fishing=True,
            )
        )
        no_fishing_class = (
            "Growing"
            if lambda_no_fishing > 1.001
            else "Declining"
            if lambda_no_fishing < 0.999
            else "Approximately stable"
        )
        fishing_class = (
            "Not estimated"
            if lambda_fishing is None
            else "Growing"
            if lambda_fishing > 1
            else "Declining"
            if lambda_fishing < 1
            else "Stable"
        )
        leslie_results.append(
            {
                "id": record["id"],
                "scientific_name": record["scientific_name"],
                "common_name": record["common_name"],
                "iucn_current": record["iucn_current"],
                "female_maturity": record["female_maturity"],
                "annual_output": annual_output,
                "female_offspring": female_offspring,
                "maximum_lifespan": record["maximum_lifespan"],
                "juvenile_survival": record["juvenile_survival"],
                "adult_survival": record["adult_survival"],
                "fishing_mortality": record["fishing_mortality"],
                "lambda_no_fishing": lambda_no_fishing,
                "no_fishing_classification": no_fishing_class,
                "lambda_adult_fishing": lambda_fishing,
                "fishing_classification": fishing_class,
                "published_lambda": record["published_lambda"],
            }
        )
    leslie_results.sort(key=lambda row: str(row["scientific_name"]))
    write_csv(output_dir / "leslie_matrix_species_results.csv", leslie_results)

    # QC against the retained workbook output.
    sheet10_by_id = {str(record["id"]): record for record in leslie_sheet_rows}
    leslie_qc: list[dict[str, Any]] = []
    for result in leslie_results:
        sheet_row = sheet10_by_id.get(str(result["id"]))
        if sheet_row is None:
            raise RuntimeError(f"Leslie result {result['id']} is absent from Sheet 10.")
        no_fishing_difference = result["lambda_no_fishing"] - float(sheet_row["lambda_no_fishing_sheet"])
        if result["lambda_adult_fishing"] is None and not finite(sheet_row["lambda_fishing_sheet"]):
            fishing_difference = None
        elif result["lambda_adult_fishing"] is not None and finite(sheet_row["lambda_fishing_sheet"]):
            fishing_difference = result["lambda_adult_fishing"] - float(sheet_row["lambda_fishing_sheet"])
        else:
            fishing_difference = math.inf
        leslie_qc.append(
            {
                "id": result["id"],
                "scientific_name": result["scientific_name"],
                "no_fishing_difference": no_fishing_difference,
                "fishing_difference": fishing_difference,
                "pass_no_fishing": abs(no_fishing_difference) <= 1e-6,
                "pass_fishing": fishing_difference is None or abs(fishing_difference) <= 1e-6,
            }
        )
    write_csv(output_dir / "leslie_qc_against_sheet10.csv", leslie_qc)
    if any(not row["pass_no_fishing"] or not row["pass_fishing"] for row in leslie_qc):
        raise RuntimeError("Reconstructed Leslie matrices do not match Sheet 10.")

    paired_leslie = [row for row in leslie_results if row["lambda_adult_fishing"] is not None]
    published_comparison = [
        row for row in leslie_results if row["published_lambda"] is not None
    ]
    no_fishing_values = np.asarray([row["lambda_no_fishing"] for row in leslie_results], dtype=float)
    paired_no = np.asarray([row["lambda_no_fishing"] for row in paired_leslie], dtype=float)
    paired_fishing = np.asarray([row["lambda_adult_fishing"] for row in paired_leslie], dtype=float)
    published_model = np.asarray(
        [row["lambda_no_fishing"] for row in published_comparison], dtype=float
    )
    published_values = np.asarray(
        [row["published_lambda"] for row in published_comparison], dtype=float
    )
    spearman_result = spearmanr(published_model, published_values)

    n_growing = int(np.sum(no_fishing_values > 1.001))
    n_declining = int(np.sum(no_fishing_values < 0.999))
    n_stable = int(np.sum((no_fishing_values >= 0.999) & (no_fishing_values <= 1.001)))
    mean_lambda_all = float(no_fishing_values.mean())
    median_lambda_all = float(np.median(no_fishing_values))
    paired_mean_no = float(paired_no.mean())
    paired_mean_fishing = float(paired_fishing.mean())
    paired_mean_change = float(np.mean(paired_fishing - paired_no))
    paired_relative_change = float(np.mean((paired_fishing - paired_no) / paired_no))
    n_fishing_below_1 = int(np.sum(paired_fishing < 1))
    n_fishing_above_1 = int(np.sum(paired_fishing > 1))
    crossing_rows = [
        row
        for row in paired_leslie
        if row["lambda_no_fishing"] > 1 and row["lambda_adult_fishing"] < 1
    ]
    median_absolute_difference = float(np.median(np.abs(published_model - published_values)))

    table5_results = [
        {"metric": "Species with complete matrix inputs", "result": len(leslie_results)},
        {
            "metric": "No-fishing classifications",
            "result": f"{n_growing} growing; {n_declining} declining; {n_stable} approximately stable",
        },
        {"metric": "Mean lambda, all no-fishing matrices", "result": f"{mean_lambda_all:.3f}"},
        {"metric": "Species with adult fishing mortality estimate", "result": len(paired_leslie)},
        {
            "metric": "Paired mean lambda, no fishing -> adult F",
            "result": f"{paired_mean_no:.3f} -> {paired_mean_fishing:.3f}",
        },
        {
            "metric": "Mean paired change",
            "result": f"{paired_mean_change:.3f} ({100 * paired_relative_change:.1f}%)",
        },
        {"metric": "Species crossing from growth to decline", "result": len(crossing_rows)},
        {
            "metric": "Published-lambda comparison",
            "result": (
                f"n = {len(published_comparison)}; Spearman rho = {spearman_result.statistic:.2f}; "
                f"p = {spearman_result.pvalue:.3f}; median absolute difference = {median_absolute_difference:.3f}"
            ),
        },
    ]
    write_csv(output_dir / "table5_leslie_matrix_summary.csv", table5_results)
    write_csv(
        output_dir / "species_crossing_growth_to_decline.csv",
        [
            {
                "scientific_name": row["scientific_name"],
                "lambda_no_fishing": row["lambda_no_fishing"],
                "lambda_adult_fishing": row["lambda_adult_fishing"],
            }
            for row in crossing_rows
        ],
    )

    # -------------------------------------------------------------------------
    # Figures 1-4
    # -------------------------------------------------------------------------
    plt.rcParams.update(
        {
            "font.size": 10,
            "axes.titlesize": 13,
            "axes.labelsize": 11,
            "xtick.labelsize": 9,
            "ytick.labelsize": 9,
            "legend.fontsize": 9,
            "figure.dpi": 120,
        }
    )

    # Figure 1: current IUCN categories.
    figure1_colors = ["#9e1b32", "#d4485b", "#f0a433", "#e4c456", "#4f8f5b", "#808080"]
    counts = [category_counts.get(category, 0) for category in CATEGORY_ORDER]
    percentages = [100.0 * count / len(data) for count in counts]
    fig1, ax1 = plt.subplots(figsize=(8.3, 5.2))
    x_positions = np.arange(len(CATEGORY_ORDER))
    bars = ax1.bar(x_positions, counts, color=figure1_colors, edgecolor="0.35", linewidth=0.7)
    ax1.set_xticks(x_positions, [CATEGORY_LABELS[category] for category in CATEGORY_ORDER])
    ax1.set_ylabel("Number of species")
    ax1.set_title("IUCN Red List categories in the study dataset (n = 236)")
    ax1.grid(axis="y", alpha=0.22)
    ax1.spines[["top", "right"]].set_visible(False)
    for bar, count, percentage in zip(bars, counts, percentages):
        ax1.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 1.5,
            f"{count}\n({percentage:.1f}%)",
            ha="center",
            va="bottom",
            fontsize=9,
        )
    ax1.set_ylim(0, max(counts) * 1.18)
    fig1.tight_layout()
    save_figure(fig1, output_dir, "figure1_iucn_categories")

    # Figure 2: threatened proportion by order.
    figure2_rows = [row for row in order_summary if row["order"] != "Total"]
    figure2_rows.sort(key=lambda row: (float(row["threatened_percentage"]), str(row["order"])))
    fig2, ax2 = plt.subplots(figsize=(8.5, 6.5))
    y_positions = np.arange(len(figure2_rows))
    bars2 = ax2.barh(
        y_positions,
        [row["threatened_percentage"] for row in figure2_rows],
        color="#2f7898",
        edgecolor="0.35",
        linewidth=0.6,
    )
    ax2.set_yticks(y_positions, [row["order"] for row in figure2_rows])
    ax2.set_xlabel("Threatened species (%)")
    ax2.set_title("Threatened proportion by taxonomic order")
    dataset_mean = 100.0 * sum(record["threatened"] == 1 for record in data) / len(data)
    ax2.axvline(dataset_mean, linestyle="--", color="#a33c3c", linewidth=1.3, label=f"Dataset mean ({dataset_mean:.1f}%)")
    ax2.set_xlim(0, 100)
    ax2.grid(axis="x", alpha=0.18)
    ax2.spines[["top", "right"]].set_visible(False)
    for bar, row in zip(bars2, figure2_rows):
        percentage = float(row["threatened_percentage"])
        ax2.text(
            min(percentage + 1.0, 96),
            bar.get_y() + bar.get_height() / 2,
            f"{percentage:.1f}%  (n={row['species']})",
            va="center",
            ha="left" if percentage < 88 else "right",
            fontsize=8.5,
        )
    ax2.legend(loc="lower right", frameon=False)
    fig2.tight_layout()
    save_figure(fig2, output_dir, "figure2_threatened_proportion_by_order")

    # Figure 3: forest plot of the main estimates presented in the report.
    forest_rows = [
        ("H1a Late maturity >15 yr", h1a_result, "neutral", "o"),
        ("H1c Maximum length >200 cm", h1c_result, "positive", "D"),
        ("H1d Generation time (per SD)", h1d_generation_result, "neutral", "o"),
        ("H1e Partial slow-trait count", h1e_result, "positive", "s"),
        ("H2a Trophic level >4.0", h2a_result, "neutral", "o"),
        ("H2b Diet breadth <=3", h2b_result, "neutral", "o"),
        ("H2c Primary piscivore", h2c_result, "neutral", "o"),
        ("H2e Apex x specialist", h2e_interaction_result, "opposite", "o"),
    ]
    fig3, ax3 = plt.subplots(figsize=(8.8, 6.1))
    y_positions3 = np.arange(len(forest_rows))[::-1]
    color_map = {"neutral": "#555555", "positive": "#237c8c", "opposite": "#a63d40"}
    for y_position, (label, result, result_type, marker) in zip(y_positions3, forest_rows):
        odds_ratio = float(result["odds_ratio"])
        low = float(result["ci_low"])
        high = float(result["ci_high"])
        color = color_map[result_type]
        ax3.errorbar(
            odds_ratio,
            y_position,
            xerr=np.asarray([[odds_ratio - low], [high - odds_ratio]]),
            fmt=marker,
            color=color,
            ecolor=color,
            markersize=6,
            capsize=0,
            linewidth=1.7,
        )
        ax3.text(high * 1.06, y_position, f"{odds_ratio:.2f}", va="center", fontsize=8.5, color=color)
    ax3.axvline(1.0, linestyle="--", color="0.25", linewidth=1.1)
    ax3.set_xscale("log")
    ax3.set_yticks(y_positions3, [row[0] for row in forest_rows])
    ax3.set_xlabel("Odds ratio (log scale; 95% confidence interval)")
    ax3.set_title("Estimated associations with threatened status")
    ax3.grid(axis="x", which="both", alpha=0.16)
    ax3.spines[["top", "right"]].set_visible(False)
    ax3.set_xlim(0.02, 25)
    fig3.tight_layout()
    save_figure(fig3, output_dir, "figure3_odds_ratio_forest_plot")

    # Figure 4: paired population projections.
    figure4_rows = sorted(paired_leslie, key=lambda row: float(row["lambda_no_fishing"]))
    fig4, ax4 = plt.subplots(figsize=(8.5, 7.0))
    y_positions4 = np.arange(len(figure4_rows))
    for y_position, row in zip(y_positions4, figure4_rows):
        ax4.plot(
            [row["lambda_no_fishing"], row["lambda_adult_fishing"]],
            [y_position, y_position],
            color="0.65",
            linewidth=1.4,
            zorder=1,
        )
    ax4.scatter(
        [row["lambda_no_fishing"] for row in figure4_rows],
        y_positions4,
        marker="o",
        s=34,
        color="#287a9b",
        label="No fishing",
        zorder=3,
    )
    ax4.scatter(
        [row["lambda_adult_fishing"] for row in figure4_rows],
        y_positions4,
        marker="s",
        s=34,
        color="#c45a35",
        label="Adult fishing mortality applied",
        zorder=3,
    )
    ax4.axvline(1.0, linestyle="--", color="0.25", linewidth=1.1)
    ax4.set_yticks(y_positions4, [row["scientific_name"] for row in figure4_rows])
    for tick_label in ax4.get_yticklabels():
        tick_label.set_fontstyle("italic")
    ax4.set_xlabel("Dominant eigenvalue, lambda")
    ax4.set_title("Exploratory female-only population projections (n = 16)")
    ax4.grid(axis="x", alpha=0.18)
    ax4.spines[["top", "right"]].set_visible(False)
    ax4.legend(loc="lower right", frameon=False)
    fig4.tight_layout()
    save_figure(fig4, output_dir, "figure4_paired_population_projections")

    # -------------------------------------------------------------------------
    # Automatic reconciliation with the values printed in the report
    # -------------------------------------------------------------------------
    trait_by_label = {row["trait"]: row for row in trait_descriptives}
    ordinal_by_test = {row["test"]: row for row in ordinal_results if row["test"] != "H2e main effect"}
    h1c_ordinal_result = next(
        row for row in ordinal_results if row["test"] == "H1c" and row["term"] == "h1c_length_above_200"
    )
    shared_aic_by_model = {row["model"]: row["AIC"] for row in h1_shared_aic}

    checks: list[dict[str, Any]] = []

    def add_check(metric: str, report_value: float, calculated_value: float, tolerance: float) -> None:
        difference = abs(float(calculated_value) - float(report_value))
        checks.append(
            {
                "metric": metric,
                "report_value": report_value,
                "calculated_value": calculated_value,
                "tolerance": tolerance,
                "absolute_difference": difference,
                "pass": difference <= tolerance,
            }
        )

    # Dataset composition.
    add_check("Species", 236, len(data), 0)
    add_check("Families", 45, len({record["family"] for record in data}), 0)
    add_check("Orders", 12, len({record["order"] for record in data}), 0)
    add_check("Sharks", 150, sum(record["lineage"] == "Shark" for record in data), 0)
    add_check("Batoids", 86, sum(record["lineage"] == "Batoid" for record in data), 0)
    for category, expected in {"CR": 23, "EN": 37, "VU": 52, "NT": 34, "LC": 78, "DD": 12}.items():
        add_check(f"IUCN {category}", expected, category_counts[category], 0)
    add_check("Threatened species", 112, sum(record["threatened"] == 1 for record in data), 0)
    add_check("Threatened percentage all species", 47.5, dataset_mean, 0.05)
    add_check("Data-sufficient species", 224, len(data_sufficient), 0)
    add_check(
        "Threatened percentage excluding DD",
        50.0,
        100.0 * np.mean([record["threatened"] for record in data_sufficient]),
        0.05,
    )
    add_check("Decreasing trend", 150, sum(record["population_trend"] == "Decreasing" for record in data), 0)
    add_check("Stable trend", 57, sum(record["population_trend"] == "Stable" for record in data), 0)
    add_check("Unknown trend", 29, sum(record["population_trend"] == "Unknown" for record in data), 0)
    add_check("Comparable prior assessments", 186, len(transition_data), 0)
    add_check("Higher threat score", 61, transition_summary[0]["species"], 0)
    add_check("Unchanged threat score", 124, transition_summary[1]["species"], 0)
    add_check("Lower threat score", 1, transition_summary[2]["species"], 0)

    # Descriptive statistics.
    descriptive_expected = {
        "Female maturity age (years)": (58, 9.04, 5.41),
        "Litter size (offspring/cycle)": (74, 17.45, 37.27),
        "Maximum total length (cm)": (221, 218.93, 224.16),
        "Generation time (years)": (57, 14.66, 6.99),
        "Trophic level": (224, 3.92, 0.26),
        "Diet breadth (prey categories)": (224, 5.33, 1.75),
    }
    for trait, (expected_n, expected_mean, expected_sd) in descriptive_expected.items():
        add_check(f"{trait} n", expected_n, trait_by_label[trait]["n"], 0)
        add_check(f"{trait} mean", expected_mean, trait_by_label[trait]["mean"], 0.005)
        add_check(f"{trait} SD", expected_sd, trait_by_label[trait]["SD"], 0.005)

    # Binary models and diagnostics.
    model_checks = [
        ("H1a OR", 1.84, h1a_result["odds_ratio"], 0.005),
        ("H1a CI low", 0.34, h1a_result["ci_low"], 0.005),
        ("H1a CI high", 10.06, h1a_result["ci_high"], 0.005),
        ("H1a p", 0.482, h1a_result["p_value"], 0.0005),
        ("H1c OR", 7.78, h1c_result["odds_ratio"], 0.005),
        ("H1c CI low", 3.97, h1c_result["ci_low"], 0.005),
        ("H1c CI high", 15.26, h1c_result["ci_high"], 0.005),
        ("H1c AIC", 267.25, h1c_result["AIC"], 0.005),
        ("H1c McFadden R2", 0.141, h1c_result["McFadden_R2"], 0.0005),
        ("H1d generation OR", 1.39, h1d_generation_result["odds_ratio"], 0.005),
        ("H1d generation CI low", 0.56, h1d_generation_result["ci_low"], 0.005),
        ("H1d generation CI high", 3.40, h1d_generation_result["ci_high"], 0.005),
        ("H1d generation p", 0.475, h1d_generation_result["p_value"], 0.0005),
        ("H1d size OR", 2.63, h1d_size_result["odds_ratio"], 0.005),
        ("H1d size CI low", 1.03, h1d_size_result["ci_low"], 0.005),
        ("H1d size CI high", 6.69, h1d_size_result["ci_high"], 0.005),
        ("H1d size p", 0.043, h1d_size_result["p_value"], 0.0005),
        ("H1d correlation", 0.70, h1d_correlation, 0.005),
        ("H1d VIF", 1.95, h1d_vif, 0.005),
        ("H1d LR p", 0.0013, h1d_lr_p, 0.00005),
        ("H1e OR", 3.00, h1e_result["odds_ratio"], 0.005),
        ("H1e CI low", 1.25, h1e_result["ci_low"], 0.005),
        ("H1e CI high", 7.18, h1e_result["ci_high"], 0.005),
        ("H1e p", 0.0136, h1e_result["p_value"], 0.00005),
        ("H2a OR", 1.58, h2a_result["odds_ratio"], 0.005),
        ("H2a p", 0.115, h2a_result["p_value"], 0.0005),
        ("H2b OR", 1.52, h2b_result["odds_ratio"], 0.005),
        ("H2b p", 0.266, h2b_result["p_value"], 0.0005),
        ("H2c OR", 1.66, h2c_result["odds_ratio"], 0.005),
        ("H2c CI low", 0.98, h2c_result["ci_low"], 0.005),
        ("H2c CI high", 2.82, h2c_result["ci_high"], 0.005),
        ("H2c p", 0.061, h2c_result["p_value"], 0.0005),
        ("H2e interaction OR", 0.15, h2e_interaction_result["odds_ratio"], 0.005),
        ("H2e interaction CI low", 0.03, h2e_interaction_result["ci_low"], 0.005),
        ("H2e interaction CI high", 0.89, h2e_interaction_result["ci_high"], 0.005),
        ("H2e interaction p", 0.037, h2e_interaction_result["p_value"], 0.0005),
        ("H2e joint cases", 8, h2e_joint_n, 0),
        ("H3 H2 cases", 3, h3_h2_cases, 0),
        ("H1e shared AIC body size", 63.20, shared_aic_by_model["Maximum length >200 cm"], 0.005),
        ("H1e shared AIC partial score", 65.77, shared_aic_by_model["Partial slow-trait count"], 0.005),
        ("H1e shared AIC generation", 72.14, shared_aic_by_model["Generation time >20 years"], 0.005),
        ("H1e shared AIC maturity", 72.92, shared_aic_by_model["Female maturity >15 years"], 0.005),
    ]
    for metric, expected, calculated, tolerance in model_checks:
        add_check(metric, expected, calculated, tolerance)

    # Ordinal H1c result explicitly quoted in the report.
    add_check("Ordinal H1c OR", 5.16, h1c_ordinal_result["proportional_odds_ratio"], 0.005)
    add_check("Ordinal H1c CI low", 3.04, h1c_ordinal_result["ci_low"], 0.005)
    add_check("Ordinal H1c CI high", 8.79, h1c_ordinal_result["ci_high"], 0.005)

    # Leslie outputs.
    leslie_checks = [
        ("Leslie matrices", 35, len(leslie_results), 0),
        ("No-fishing growing", 26, n_growing, 0),
        ("No-fishing declining", 8, n_declining, 0),
        ("No-fishing stable", 1, n_stable, 0),
        ("Mean no-fishing lambda", 1.078, mean_lambda_all, 0.0005),
        ("Median no-fishing lambda", 1.065, median_lambda_all, 0.0005),
        ("Paired fishing species", 16, len(paired_leslie), 0),
        ("Paired mean no fishing", 1.028, paired_mean_no, 0.0005),
        ("Paired mean fishing", 0.960, paired_mean_fishing, 0.0005),
        ("Paired mean change", -0.068, paired_mean_change, 0.0005),
        ("Paired relative change percent", -6.7, 100.0 * paired_relative_change, 0.05),
        ("Fishing scenarios below 1", 10, n_fishing_below_1, 0),
        ("Fishing scenarios above 1", 6, n_fishing_above_1, 0),
        ("Crossing growth to decline", 3, len(crossing_rows), 0),
        ("Published lambda n", 34, len(published_comparison), 0),
        ("Published lambda Spearman rho", 0.21, spearman_result.statistic, 0.005),
        ("Published lambda Spearman p", 0.235, spearman_result.pvalue, 0.001),
        ("Published lambda median absolute difference", 0.066, median_absolute_difference, 0.0005),
    ]
    for metric, expected, calculated, tolerance in leslie_checks:
        add_check(metric, expected, calculated, tolerance)

    write_csv(output_dir / "report_reconciliation.csv", checks)
    failed_checks = [row for row in checks if not row["pass"]]
    if failed_checks:
        write_csv(output_dir / "failed_reconciliation_checks.csv", failed_checks)
        raise RuntimeError(
            "One or more calculated values do not match the dissertation within tolerance. "
            "See report_reconciliation.csv."
        )

    # -------------------------------------------------------------------------
    # Human-readable verification report
    # -------------------------------------------------------------------------
    verification_lines = [
        "# Python analysis validation",
        "",
        f"- Dataset: `{dataset_path.name}`",
        f"- Species analysed: **{len(data)}**",
        f"- Reconciliation checks passed: **{len(checks)}/{len(checks)}**",
        f"- Sheet 9 coding checks passed: **{sum(row['matching_rows'] for row in coding_qc)} comparisons**",
        f"- Sheet 10 Leslie checks passed: **{len(leslie_qc)} species**",
        "",
        "## Principal reproduced results",
        "",
        f"- Threatened species: **112/236 (47.5%)**; excluding Data Deficient species: **112/224 (50.0%)**.",
        (
            "- Maximum length >200 cm: **OR "
            f"{h1c_result['odds_ratio']:.2f}, 95% CI {h1c_result['ci_low']:.2f}-{h1c_result['ci_high']:.2f}, "
            f"p = {h1c_result['p_value']:.3e}**."
        ),
        (
            "- Body-size-adjusted generation time: **OR "
            f"{h1d_generation_result['odds_ratio']:.2f}, 95% CI "
            f"{h1d_generation_result['ci_low']:.2f}-{h1d_generation_result['ci_high']:.2f}, "
            f"p = {h1d_generation_result['p_value']:.3f}**."
        ),
        (
            "- Partial slow-trait count: **OR "
            f"{h1e_result['odds_ratio']:.2f}, 95% CI {h1e_result['ci_low']:.2f}-{h1e_result['ci_high']:.2f}, "
            f"p = {h1e_result['p_value']:.4f}**."
        ),
        (
            "- Primary piscivory: **OR "
            f"{h2c_result['odds_ratio']:.2f}, 95% CI {h2c_result['ci_low']:.2f}-{h2c_result['ci_high']:.2f}, "
            f"p = {h2c_result['p_value']:.3f}**."
        ),
        (
            "- H2e interaction: **OR "
            f"{h2e_interaction_result['odds_ratio']:.2f}, 95% CI "
            f"{h2e_interaction_result['ci_low']:.2f}-{h2e_interaction_result['ci_high']:.2f}, "
            f"p = {h2e_interaction_result['p_value']:.3f}**."
        ),
        (
            "- Paired population projections: mean lambda **"
            f"{paired_mean_no:.3f} -> {paired_mean_fishing:.3f}** after adult fishing mortality."
        ),
        "",
        "## Reproducibility notes",
        "",
        "- H1b is correctly defined as litter size <2 per reproductive cycle; the exposed group contains zero species.",
        "- H1d uses population-standardisation (ddof=0), which is necessary to reproduce the reported odds ratios.",
        "- openpyxl is used only for Excel import; the analysis and figures use the software stated in the dissertation.",
    ]
    (output_dir / "analysis_validation.md").write_text("\n".join(verification_lines) + "\n", encoding="utf-8")

    summary_lines = [
        "ELASMOBRANCH STATISTICAL ANALYSIS - VALIDATED",
        "================================================",
        f"Input workbook: {dataset_path.name}",
        f"Output directory: {output_dir.name}",
        f"Species: {len(data)}; families: {len({record['family'] for record in data})}; orders: {len({record['order'] for record in data})}",
        "Threatened: 112/236 (47.5%); excluding DD: 112/224 (50.0%)",
        (
            f"H1c maximum length >200 cm: OR {h1c_result['odds_ratio']:.2f} "
            f"(95% CI {h1c_result['ci_low']:.2f}-{h1c_result['ci_high']:.2f}), p <0.0001"
        ),
        (
            f"H2c primary piscivore: OR {h2c_result['odds_ratio']:.2f} "
            f"(95% CI {h2c_result['ci_low']:.2f}-{h2c_result['ci_high']:.2f}), "
            f"p = {h2c_result['p_value']:.3f}"
        ),
        f"Leslie matrices: {len(leslie_results)}; paired scenarios: {len(paired_leslie)}; mean lambda {paired_mean_no:.3f} -> {paired_mean_fishing:.3f}",
        f"Report reconciliation checks passed: {len(checks)}/{len(checks)}",
    ]
    (output_dir / "verified_analysis_summary.txt").write_text("\n".join(summary_lines) + "\n", encoding="utf-8")

    return {
        "data": data,
        "checks": checks,
        "output_dir": output_dir,
        "h1c_result": h1c_result,
        "paired_mean_no": paired_mean_no,
        "paired_mean_fishing": paired_mean_fishing,
        "version_warnings": version_warnings,
    }


def parse_arguments(argv: Sequence[str]) -> tuple[Path, Path]:
    if len(argv) > 3:
        raise SystemExit(
            "Usage: python Elasmobranch_Statistical_Analysis.py [DATASET.xlsx] [OUTPUT_DIRECTORY]"
        )
    dataset = Path(argv[1]).expanduser().resolve() if len(argv) >= 2 else DEFAULT_DATASET
    output_dir = Path(argv[2]).expanduser().resolve() if len(argv) >= 3 else DEFAULT_OUTPUT_DIR
    return dataset, output_dir


def main() -> None:
    dataset_path, output_dir = parse_arguments(sys.argv)
    print(f"Input workbook: {dataset_path}")
    print(f"Output directory: {output_dir}")
    result = run_analysis(dataset_path, output_dir)
    print("Analysis complete.")
    print(f"All {len(result['checks'])} report reconciliation checks passed.")
    print(
        "H1c maximum length >200 cm: "
        f"OR {result['h1c_result']['odds_ratio']:.2f} "
        f"(95% CI {result['h1c_result']['ci_low']:.2f}-"
        f"{result['h1c_result']['ci_high']:.2f})."
    )
    print(
        f"Paired mean lambda: {result['paired_mean_no']:.3f} -> "
        f"{result['paired_mean_fishing']:.3f}."
    )
    if result["version_warnings"]:
        print("Version warnings were written to software_versions.txt.")
    else:
        print("The Python, NumPy, SciPy, statsmodels and Matplotlib versions match the report exactly.")


if __name__ == "__main__":
    main()
