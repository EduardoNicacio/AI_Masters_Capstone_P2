# Notes

## Environment

- Python 3.13.17, Windows, `.venv` (git-ignored) with numpy, pandas, matplotlib, seaborn, scipy, jupyter, nbconvert, ipykernel, python-docx.
- `requirements.txt` generated with: `cmd /c ".venv\Scripts\python -m pip freeze > requirements.txt"` (plain `>` in PowerShell would write UTF-16).
- `pywinpty==3.1.2` appears in `requirements.txt` with the marker `; sys_platform == "win32"` appended, because pywinpty is a Windows-only dependency of jupyter; the marker keeps installs working on other platforms.

## Dataset Integrity

- File: `noshowappointments-kagglev2-may-2016.csv` (Medical Appointment No Shows, Kaggle, Joni Hoppen, CC BY-NC-SA 4.0); this is not the Project 1 dataset.
- SHA-256: `9132d3e7d0246617df9041d3764f20ad6f08e7b0d9f0997fa254fc5e52eda27d`.
- `.gitattributes` rule (`*.csv -text`) added before the CSV was committed, committed blob equals working file.

## Report Build

- `report/build_report.py` clones the APA template's own paragraph/run properties; no fonts, sizes, margins or spacing are set by hand.
- PDF exported with Microsoft Word via PowerShell COM (`ExportAsFixedFormat`, `wdExportFormatPDF = 17`).
- The APA template is committed at `report/template/apa-7-template-word-doc.docx`.

## Verification Performed (so far)

- Notebook executed top to bottom with nbconvert multiple times, exit 0, all assertions pass.
- Checkpoints verified: raw shape 110,527 x 14; 0 missing; 0 duplicates; 62,299 unique patients; 110,521 cleaned rows; 62,298 analysis rows; date range checked; 12,976 no-shows (20.83%); wait days mean 13.02, median 6, SD 17.77, IQR 0-21, max 179; age mean 36.70, median 36; contingency counts; missed rates 3.39 / 24.62 / 30.89 / 32.30; chi-square 5596.14; df 3; Cramér's V 0.300; minimum expected count 1799.
- `requirements.txt` re-installed into a second clean environment (`verifyenv` outside the repo); the notebook was re-executed there successfully with a temporary kernel: pip install exit 0, nbconvert exit 0, 22 code cells with sequential execution counts 1–22, zero error outputs, "All expected counts verified" present, and `analysis.ipynb` unmodified in git.
- PDF: 13 pages rendered to images and checked for placeholder text, broken page breaks and clipped figures — none found.

## Final Confirmations

- Notebook runs top to bottom with zero errors: final `nbconvert --execute --inplace` run exited 0; 22 code cells with sequential execution counts 1–22; zero error outputs.
- Exactly one hypothesis test: `scipy.stats.chi2_contingency` appears once in the notebook; no other statistical test and only one printed p-value; the SMS context cell is descriptive only.
- Every number in `module_summary.pdf` matches a notebook output (verified paragraph by paragraph against executed outputs: 110,527 x 14; 62,299; 110,521; 62,298; 12,976 / 20.83%; 13.02 / 6 / 17.77 / 0-21 / 179; 36.70 / 36; 10.18 raw mean; contingency 19,052/669, 11,606/3,790, 12,815/5,727, 5,849/2,790; rates 3.39/24.62/30.89/32.30%; SMS 17.04% (39,787) vs 27.52% (22,511); chi-square 5596.14, df 3, V 0.300, min expected about 1,799; dates 2016-04-29 to 2016-06-08).
- In-text citations and References match one to one: Hoppen 2017 (2 parenthetical), McHugh 2013 (1 parenthetical + 1 narrative), Lusa et al. 2024 (1 narrative + 1 parenthetical), Dantas et al. 2018 (1 parenthetical), Greenland et al. 2016 (2 narrative + 2 parenthetical); References lists exactly those five, alphabetical, no uncited entries.
- No leftover template text: DOCX and all 13 PDF pages checked; zero occurrences of Antioch, AUSB, "Your Full Title", "Your Name Here", "goes here", "Input your references", "First Sub-heading", "See other".
- CSV SHA-256 unchanged: `9132d3e7d0246617df9041d3764f20ad6f08e7b0d9f0997fa254fc5e52eda27d` (working file matches the committed blob; `*.csv -text` active).
- No secrets, `.venv`, or checkpoint folders committed: `git ls-files` shows 16 files, none matching `.venv`/checkpoints; a repository-wide grep for key/secret/password/token patterns found only false positives (`asttokens` package, a `FORBIDDEN_PLACEHOLDERS` variable name).

## Rubric Audit — docs/4. Rubric.md (every criterion)

### Technical Implementation

1. **Data Ingestion — PASS.** `analysis.ipynb` section 2 "Data loading": `df.head()`, `df.dtypes`, `df.info()` before and after type conversion (PatientId as text, dates to datetime, categories to category); raw shape asserted as (110527, 14).
2. **Descriptive Statistics — PASS.** Section 4: numeric `describe()` (Age, wait_days), categorical `describe()`, `value_counts()` for Gender, No-show, SMS_received, five health flags, wait category, top 10 neighbourhoods, quantile/skew exploration of Age and wait_days, Markdown note after each block.
3. **Visualizations — PASS.** Section 5: Figures 1–3 (histogram with median, rate bar chart, grouped SMS bar chart), each with descriptive title and both axis labels with units, saved to `figures/` at 300 dpi.
4. **Hypothesis Test — PASS.** Section 7: H0 and H1 stated in Markdown, one `chi2_contingency` call in code, statistic (5596.14), df (3), raw p-value (0.0, explained as underflow) and Cramer's V (0.300) printed, assumptions checked in code.
5. **Notebook Summary — PASS.** Section 8 "# 8. Summary" is the last cell, exactly 5 sentences covering exploration, an interesting finding (3.39% → 24.62% jump; SMS pattern), and challenges (repeat visits, skewed wait).
6. **Reproducibility — PASS.** `requirements.txt` generated with `cmd /c "... pip freeze > requirements.txt"`; re-installed into a second clean environment (exit 0) where the notebook re-executed with zero errors.
7. **Interpretation of Statistics — PASS.** Report Methods/Results interpret mean 13.02 vs median 6 as right skew, IQR 0–21, Age mean 36.70 ≈ median 36, and the 20.83% no-show rate accurately against notebook outputs.
8. **Test Selection Justification — PASS.** Report Methods: both variables categorical; chi-square compares observed vs expected counts; cited McHugh (2013) for suitability to nominal data and for pairing with Cramer's V; assumptions listed with how each was checked.
9. **Results Interpretation — PASS.** Report Results: Figures 1–3 referenced by number with their values; chi-square(3, N = 62,298) = 5596.14, p < .001, Cramer's V = 0.300; Greenland et al. (2016) used for correct p-value meaning; underflow explained.
10. **Limitations and Bias — PASS.** Report section "Limitations and Potential Bias": seven limitations (one city/six weeks; not random; observational confounding; SMS non-random assignment as confounding pattern; one-row-per-patient trade-off; missing variables; ethical risk) each explained and tied to results.
11. **Citation Requirements — PASS.** Required article Lusa et al. (2024) cited for screening principles; four additional peer-reviewed/data sources cited (McHugh, Dantas, Greenland, Hoppen); citations used for concepts, method choices and assumptions only; References ends the report with five entries, all cited.
12. **Report Organization and Clarity — PASS.** `module_summary.pdf` has Overview (3 sentences, dataset name + link), Dataset Description (5 sentences, representation, 110,527 x 14, analysis set, key variables), Methods, Results, Interpretation for a Non-Technical Audience, Limitations and Potential Bias, References on a new page; verified on all 13 rendered pages.
13. **Non-Technical Explanation — PASS.** Report section uses everyday language with no statistical symbols and rates as "about 3 in 100" / "about 25 to 32 in 100" patients (verified: zero occurrences of chi-square symbol, p, V, or % in that section).
14. **Dataset Appropriateness — PASS.** CSV with 110,527 rows x 14 columns (>= 500 and >= 6), numeric (Age, wait_days) and categorical (wait_category, No-show, Gender, neighbourhood) variables, real Kaggle data (Joni Hoppen, CC BY-NC-SA 4.0), not the Project 1 NYC Airbnb dataset.
15. **Workflow Completeness — PASS.** Repo contains executed notebook, report PDF built from the committed template by a committed script, figures, requirements, README, notes, dataset, docs; staged git history (scaffold → dataset → notebook sections 1–4 → sections 5–8 → report → README/notes → audit).

### Analytical Reasoning

16. **Visualization Comparison — PASS.** Section 6 "Comparing the visual models" explains what each figure reveals and its limits, and states why Figure 2 best supports the question (it shows the outcome rate across the exact categories entering the test).

### Communication and Presentation

17. **Notebook Organization — PASS.** Eight numbered Markdown headings in order: 1 Setup, 2 Data loading, 3 Data screening, 4 Descriptive statistics, 5 Visualizations, 6 Comparing the visual models, 7 Hypothesis test, 8 Summary, with sub-headings per block.
18. **Code Readability and Documentation — PASS.** Functions (`categorise_wait`, `check_expected_counts`, test/figure helpers) carry docstrings; comments explain why (e.g. independence rule, underflow note); no unused imports; relative paths (`CSV_PATH`, `FIGURES_DIR`).

**Overall: 18/18 PASS.**
