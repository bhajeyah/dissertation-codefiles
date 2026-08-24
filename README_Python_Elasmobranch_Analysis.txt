ELASMOBRANCH DISSERTATION STATISTICAL ANALYSIS
==============================================

Files
-----
Elasmobranch_Statistical_Analysis.py
    Complete Python workflow for the analyses and figures reported in the
    dissertation.

requirements_exact.txt
    Package versions used for the analysis.

python_analysis_outputs/
    Reproduced tables, figures, model diagnostics, species-level coding checks,
    Leslie-matrix checks and report-value reconciliation results.

Analytical environment
----------------------
Python 3.13.5
NumPy 2.3.5
SciPy 1.17.0
statsmodels 0.14.6
Matplotlib 3.10.8
openpyxl 3.1.5 (Excel import only)

Input workbook
--------------
Elasmobranch_Population_Dynamics_Analysis(2).xlsx

Running the analysis
--------------------
Place the script and workbook in the same directory and run:

python Elasmobranch_Statistical_Analysis.py

Input and output paths may also be supplied explicitly:

python Elasmobranch_Statistical_Analysis.py \
  "Elasmobranch_Population_Dynamics_Analysis(2).xlsx" \
  "python_analysis_outputs"

Analysis reproduced
-------------------
1. Dataset composition, IUCN categories, population trends and changes between
   current and previous assessments.
2. Descriptive statistics for the continuous traits.
3. Binary logistic regressions for estimable H1 and H2 hypotheses.
4. The H1d model of generation time adjusted for log maximum length.
5. Shared-case AIC comparisons for the supplementary H1e score.
6. The H2e high-trophic-level by dietary-specialist interaction.
7. Inspection of the sparse H3 cross-classification.
8. Proportional-odds ordinal logistic sensitivity analyses.
9. Female-only Leslie matrices with and without adult fishing mortality.
10. Figures 1-4 using Matplotlib.

Validated results
-----------------
The supplied workbook produced 236 species, 45 families and 12 orders. All 103
report-value checks passed, all 2,240 species-level coding comparisons matched
Sheet 9, and all 35 reconstructed Leslie matrices matched Sheet 10 within the
specified numerical tolerance.

Key coding decisions
--------------------
- Data Deficient species are excluded from inferential models.
- H1b is defined as litter size below two offspring per reproductive cycle.
- H1d uses population-standardised variables (ddof=0) to reproduce the reported
  odds ratios.
- H2c uses the documented deterministic primary-prey text rule.
- Binary logistic models use Wald 95% confidence intervals.
- Adult fishing mortality modifies adult survival by exp(-F).
