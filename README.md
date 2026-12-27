# Days Before the Appointment and Missed Visits — Udacity AI Masters Capstone, Project 2

## Project Description

This project asks whether the number of days between booking and the appointment date is associated with missed appointments in a Brazilian public health clinic dataset. The repository contains a single executed Jupyter notebook with data screening, descriptive statistics, three figures, and one chi-square test of independence, plus a written report exported as a PDF (`module_summary.pdf`).

## Dataset

- **Name:** Medical Appointment No Shows
- **Source:** <https://www.kaggle.com/datasets/joniarroba/noshowappointments>
- **Author:** Joni Hoppen
- **Licence:** CC BY-NC-SA 4.0
- **Local file:** `noshowappointments-kagglev2-may-2016.csv`, stored byte-for-byte unchanged in the repository root.
- **SHA-256:** `9132d3e7d0246617df9041d3764f20ad6f08e7b0d9f0997fa254fc5e52eda27d`
- This is not the Project 1 dataset.

## Repository Contents

- `analysis.ipynb` — executed analysis notebook (screening, descriptives, three figures, one chi-square test).
- `module_summary.pdf` — written report exported from Microsoft Word (APA 7 format).
- `requirements.txt` — pinned Python dependencies (`pip freeze`).
- `figures/` — `figure_1.png`, `figure_2.png`, `figure_3.png`.
- `report/` — `build_report.py` (builds the DOCX report), `template/` (`apa-7-template-word-doc.docx`), and `module_summary.docx`.
- `notes.md` — environment, dataset-integrity, and verification notes.
- `docs/` — project overview, environment setup, instructions, and rubric.

## Setup

Requires Python 3.9 or newer (tested on Python 3.13).

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

## How to Run

**(a) Run the notebook**

Open it interactively:

```powershell
jupyter notebook analysis.ipynb
```

Or execute it from the command line (rewriting the notebook in place):

```powershell
python -m nbconvert --to notebook --execute --inplace analysis.ipynb
```

**(b) Regenerate the report**

```powershell
python report/build_report.py
```

Then open `report/module_summary.docx` in Microsoft Word and export it to PDF (the PDF in the repository root was produced that way).

`requirements.txt` was generated with `pip freeze` run through `cmd /c` (for example, `cmd /c ".venv\Scripts\python -m pip freeze > requirements.txt"`), because plain `>` redirection in PowerShell writes UTF-16 text.

## Results in Brief

- The analysis set contains **62,298 patients**; **20.83%** missed their appointment.
- The missed-appointment rate climbs from **3.39%** for same-day appointments to **32.30%** for appointments booked **31+ days** ahead.
- A chi-square test of independence was significant: **χ²(3, N = 62,298) = 5596.14, p < .001**, **Cramér's V = 0.300**.
- Longer waiting times between booking and appointment are associated with higher missed-visit rates, with a moderate effect size.
