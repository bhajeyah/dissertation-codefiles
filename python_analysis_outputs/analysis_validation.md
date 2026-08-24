# Python analysis validation

- Dataset: `Elasmobranch_Population_Dynamics_Analysis(2).xlsx`
- Species analysed: **236**
- Reconciliation checks passed: **103/103**
- Sheet 9 coding checks passed: **2240 comparisons**
- Sheet 10 Leslie checks passed: **35 species**

## Principal reproduced results

- Threatened species: **112/236 (47.5%)**; excluding Data Deficient species: **112/224 (50.0%)**.
- Maximum length >200 cm: **OR 7.78, 95% CI 3.97-15.26, p = 2.347e-09**.
- Body-size-adjusted generation time: **OR 1.39, 95% CI 0.56-3.40, p = 0.475**.
- Partial slow-trait count: **OR 3.00, 95% CI 1.25-7.18, p = 0.0136**.
- Primary piscivory: **OR 1.66, 95% CI 0.98-2.82, p = 0.061**.
- H2e interaction: **OR 0.15, 95% CI 0.03-0.89, p = 0.037**.
- Paired population projections: mean lambda **1.028 -> 0.960** after adult fishing mortality.

## Reproducibility notes

- H1b is correctly defined as litter size <2 per reproductive cycle; the exposed group contains zero species.
- H1d uses population-standardisation (ddof=0), which is necessary to reproduce the reported odds ratios.
- openpyxl is used only for Excel import; the analysis and figures use the software stated in the dissertation.
