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

## Sources Checked

- Greenland et al. (2016) was checked in full (open access, PMC4877414; full text retrieved from the Europe PMC REST API). The full text supports what it is cited for: the P value as a measure of compatibility between the data and the model used to compute it (including the null hypothesis), the misconception that the P value is the probability that the test hypothesis is true, and the misconception that statistical significance indicates a scientifically or substantively important relation. It contains no discussion of generalizing findings to other places or periods and no warning about P values being read as evidence of causation, so those claims were removed during review; the generalization limit is now stated in the author's own voice.
- Dantas et al. (2018) was verified at abstract level (Europe PMC, PMID 29482948); the abstract states that "the most commonly reported significant determinants of no-show were high lead time and prior no-show history", which supports the lead-time motivation and the new prior-no-show-history limitation.
- McHugh (2013) and Lusa et al. (2024) were read in full; Hoppen (2017) author, title, year and licence were confirmed through the Kaggle dataset API.

## Verification Performed

- Notebook executed top to bottom from a fresh kernel with nbconvert (final run exit 0): 66 cells, 22 code cells with sequential execution counts 1–22, zero error outputs, exactly one `chi2_contingency` call and one printed p-value.
- Hard-coded checkpoint assertions were removed during review: the notebook now keeps only the real assumption checks in the chi-square cell (every expected count is at least 5; wait categories are mutually exclusive and each patient appears exactly once; the observed table holds raw integer frequencies), and all three pass. No `EXPECTED_*` constants, `check_expected_counts`, bare `assert`, or literal-result comparison remain.
- Checkpoints verified externally (outside the notebook, not hard-coded in it): raw shape 110,527 x 14; 0 missing; 0 duplicates; 62,299 unique raw patients; 110,521 cleaned rows; 62,298 analysis rows; dates 2016-04-29 to 2016-06-08; 12,976 no-shows (20.83%); wait days mean 13.02, median 6, SD 17.77, IQR 0–21, max 179; age mean 36.70, median 36; contingency counts 19,052/669, 11,606/3,790, 12,815/5,727, 5,849/2,790; missed rates 3.39 / 24.62 / 30.89 / 32.30%; SMS overall 17.04% (39,787) vs 27.52% (22,511); chi-square 5596.14; df 3; raw p printed as 0.0 (floating-point underflow, reported as p < .001); Cramér's V 0.300; smallest expected count 1,799.41; Figure 1 first bar 1 day wide and later bars 5 days wide.
- Clean-environment test on the final notebook: `requirements.txt` re-installed into a fresh second environment (`verifyenv2` outside the repo; pip upgrade exit 0, `pip install -r requirements.txt` exit 0, including the `pywinpty` Windows marker). The final notebook was executed there with a temporary kernel (`capstone-verify2`, nbconvert without `--inplace`): exit 0, 66 cells, 22 code cells with sequential execution counts 1–22, zero error outputs, the reviewed outputs present (Figure 1 print "19,721 of 62,298 (31.66%)", chi-square 5596.1354397874575, Cramér's V 0.2997140182325258, three assumption checks PASS), and `analysis.ipynb` SHA-256 unchanged (`37b47167…`). Temporary kernel, environment and output notebook were deleted afterwards. (An earlier clean-environment run on the pre-review notebook also passed; `requirements.txt` did not change.)
- PDF: 13 pages rendered to images and checked for placeholder text, broken page breaks and clipped figures — none found (checked again after the review fixes).

## Final Confirmations

- Notebook runs top to bottom with zero errors: final `nbconvert --execute --inplace` run from a fresh kernel exited 0; 66 cells, 22 code cells with sequential execution counts 1–22; zero error outputs.
- Exactly one hypothesis test: `scipy.stats.chi2_contingency` appears once in the notebook; no other statistical test and only one printed p-value; the SMS context cell is descriptive only.
- Every number in `module_summary.pdf` matches a notebook output (verified paragraph by paragraph against executed outputs: 110,527 x 14; 62,299 checked externally; 110,521; 62,298; 12,976 / 20.83%; 13.02 / 6 / 17.77 / 0-21 / 179; 36.70 / 36; 10.18 raw mean; contingency 19,052/669, 11,606/3,790, 12,815/5,727, 5,849/2,790; rates 3.39/24.62/30.89/32.30%; SMS 17.04% (39,787) vs 27.52% (22,511); chi-square 5596.14, df 3, V 0.300, min expected about 1,799; dates 2016-04-29 to 2016-06-08; Figure 1 bin widths 1 day for the first bar and 5 days for the rest; non-technical SMS gaps of about 1 and about 6 to 8 patients in 100 match 25.03 − 23.93 = 1.10, 34.52 − 28.53 = 5.99, and 37.39 − 29.29 = 8.10 percentage points).
- In-text citations and References match one to one: Hoppen 2017 (2 parenthetical: Overview, Dataset Description), McHugh 2013 (1 parenthetical + 1 narrative, Methods), Lusa et al. 2024 (1 narrative + 1 parenthetical, Methods), Dantas et al. 2018 (1 parenthetical in Methods + 1 narrative in Limitations), Greenland et al. 2016 (1 narrative in Results + 1 parenthetical in Limitations); References lists exactly those five, alphabetical, no uncited entries.
- No leftover template text: DOCX and all 13 PDF pages checked; zero occurrences of Antioch, AUSB, "Your Full Title", "Your Name Here", "goes here", "Input your references", "First Sub-heading", "See other".
- Review fixes confirmed in the rebuilt report and notebook: Figure 1 annotation reads "19,721 patients (31.7% of the analysis set)" and its y-axis reads "Number of patients"; the Figure 1 x-axis label states the 1-day and 5-day bar widths (no doubled "days ... (days)") and the report text mentions the bin widths; the non-technical section says the SMS gap was small for 1–7 days (about 1 patient in 100) and larger for the two longer waits (about 6 to 8 patients in 100), matching the notebook's "1.1 / 6.0 / 8.1 percentage points" wording in section 6; the Greenland citation rests only on claims the full text supports (compatibility definition, not the probability that the null is true, significance not showing importance) and the generalization limit is uncited; "Vitória" and "Cramér's V" are spelled with accents everywhere in the report and notebook; the missing-variables limitation says "why patients missed appointments" (tightened after review from "why patients missed them", where "them" could be read as the variables rather than the patients); the full SMS percentages appear in Results only and Limitations refers back to them without numbers; the new prior-no-show-history limitation cites Dantas et al. (2018) and explains that keeping the earliest booking per patient leaves no earlier appointment history to examine.
- CSV SHA-256 unchanged: `9132d3e7d0246617df9041d3764f20ad6f08e7b0d9f0997fa254fc5e52eda27d` (working file matches the committed blob; `*.csv -text` active).
- No secrets, `.venv`, or checkpoint folders committed: `git ls-files` shows 19 files, none matching `.venv`/checkpoints; a repository-wide grep for key/secret/password/token patterns found only false positives (`asttokens` package, a `FORBIDDEN_PLACEHOLDERS` variable name).
- APA template unchanged (`git diff` on `report/template/apa-7-template-word-doc.docx` is empty); report rebuilt with `report/build_report.py` (charts without in-image titles from `report/figures/`; the notebook's `figures/` keep their titles), then `report/italicize_symbols.py`, then exported with Word. Neither script sets fonts, sizes, margins or spacing.

## Rubric Audit — docs/4. Rubric.md (every criterion)

### Technical Implementation

1. **Data Ingestion — PASS.** `analysis.ipynb` section 2 "Data loading": `df.head()`, `df.dtypes`, `df.info()` before and after type conversion (PatientId as text, dates to datetime, categories to category); raw shape printed as (110527, 14).
2. **Descriptive Statistics — PASS.** Section 4: numeric `describe()` (Age, wait_days), categorical `describe()`, `value_counts()` for Gender, No-show, SMS_received, five health flags, wait category, top 10 neighbourhoods, quantile/skew exploration of Age and wait_days, Markdown note after each block.
3. **Visualizations — PASS.** Section 5: Figures 1–3 (histogram with median, rate bar chart, grouped SMS bar chart), each with descriptive title and both axis labels with units, saved to `figures/` at 300 dpi.
4. **Hypothesis Test — PASS.** Section 7: H0 and H1 stated in Markdown, one `chi2_contingency` call in code, statistic (5596.14), df (3), raw p-value (0.0, explained as underflow) and Cramér's V (0.300) printed; the real assumption checks run in code (expected counts at least 5, one row per patient, raw integer frequencies) and pass, with no hard-coded checkpoint assertions.
5. **Notebook Summary — PASS.** Section 8 "# 8. Summary" is the last cell, exactly 5 sentences covering exploration, an interesting finding (3.39% → 24.62% jump; SMS pattern), and challenges (repeat visits, skewed wait).
6. **Reproducibility — PASS.** `requirements.txt` generated with `cmd /c "... pip freeze > requirements.txt"`; re-installed into a second clean environment (pip install exit 0), where the final notebook re-executed with zero errors (verified again after the review edits).
7. **Interpretation of Statistics — PASS.** Report Methods/Results interpret mean 13.02 vs median 6 as right skew, IQR 0–21, Age mean 36.70 ≈ median 36, and the 20.83% no-show rate accurately against notebook outputs.
8. **Test Selection Justification — PASS.** Report Methods: both variables categorical; chi-square compares observed vs expected counts; cited McHugh (2013) for suitability to nominal data and for pairing with Cramér's V; assumptions listed with how each was checked.
9. **Results Interpretation — PASS.** Report Results: Figures 1–3 referenced by number with their values; chi-square(3, N = 62,298) = 5596.14, p < .001, Cramér's V = 0.300; Greenland et al. (2016) used for the p-value meaning the full text supports (compatibility with the null under the test's assumptions, not the probability that the null is true, and significance not showing that a relation is large or important); underflow explained.
10. **Limitations and Bias — PASS.** Report section "Limitations and Potential Bias": eight limitations (one city/six weeks; not random; observational confounding; SMS non-random assignment as confounding pattern; one-row-per-patient trade-off; prior no-show history cannot be examined because only the earliest booking per patient is kept, citing Dantas et al., 2018; missing variables; ethical risk) each explained and tied to results.
11. **Citation Requirements — PASS.** Required article Lusa et al. (2024) cited for screening principles; four additional peer-reviewed/data sources cited (McHugh, Dantas, Greenland, Hoppen); citations used for concepts, method choices and assumptions only; References ends the report with five entries, all cited.
12. **Report Organization and Clarity — PASS.** `module_summary.pdf` has Overview (3 sentences, dataset name + link), Dataset Description (5 sentences, representation, 110,527 x 14, analysis set, key variables), Methods, Results, Interpretation for a Non-Technical Audience, Limitations and Potential Bias, References on a new page; verified on all 13 rendered pages.
13. **Non-Technical Explanation — PASS.** Report section uses everyday language with no statistical symbols and rates as "about 3 in 100" / "about 25 to 32 in 100" patients, with the SMS gap described as about 1 patient in 100 for 1–7 days and about 6 to 8 patients in 100 for the two longer waits (verified: zero occurrences of chi-square symbol, p, V, or % in that section).
14. **Dataset Appropriateness — PASS.** CSV with 110,527 rows x 14 columns (>= 500 and >= 6), numeric (Age, wait_days) and categorical (wait_category, No-show, Gender, neighbourhood) variables, real Kaggle data (Joni Hoppen, CC BY-NC-SA 4.0), not the Project 1 NYC Airbnb dataset.
15. **Workflow Completeness — PASS.** Repo contains executed notebook, report PDF built from the committed template by a committed script, figures, requirements, README, notes, dataset, docs; staged git history (scaffold → dataset → notebook sections 1–4 → sections 5–8 → report → README/notes → audit).

### Analytical Reasoning

16. **Visualization Comparison — PASS.** Section 6 "Comparing the visual models" explains what each figure reveals and its limits, and states why Figure 2 best supports the question (it shows the outcome rate across the exact categories entering the test).

### Communication and Presentation

17. **Notebook Organization — PASS.** Eight numbered Markdown headings in order: 1 Setup, 2 Data loading, 3 Data screening, 4 Descriptive statistics, 5 Visualizations, 6 Comparing the visual models, 7 Hypothesis test, 8 Summary, with sub-headings per block.
18. **Code Readability and Documentation — PASS.** Functions (`categorise_wait`, `build_observed_table`, `run_chi_square_test`) carry docstrings; comments explain why (e.g. the one-day first histogram bin isolating same-day bookings, excluding the derived `no_show` flag from the numeric summary); the independence rule and the underflow limit are explained in the surrounding Markdown; no unused imports; relative paths (`CSV_PATH`, `FIGURES_DIR`).

**Overall: 18/18 PASS.**
