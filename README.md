<p align="center">
  <img src="banner.svg" width="100%" alt="ClassIQ AI — institution management system with AI" />
</p>

# ClassIQ AI

**ClassIQ AI** is a desktop **institution / school management system** with AI features, built in **Python** (Tkinter UI). It manages students, attendance, assessments, teachers, fees, academic calendar, and generates professional PDF reports.

> This repository ships **sample data only**. No real student, teacher, or patient records, no face images, no credentials, no API keys.

---

## Overview

ClassIQ helps schools, clinics, and academies run day-to-day operations from one app:

- **Students** — roster, profiles, promotion, activation/deactivation (nothing is hard-deleted)
- **Attendance** — manual + camera/face attendance
- **Assessments** — tests, exams, marks, subject-wise records, assignment tracking
- **Fees** — structures, per-student records, payments, due dates, receipts/reminders
- **Teachers** — records + role-based access; teacher records are deactivated, not hard-deleted
- **Reports** — **full student report (PDF)** with personal details, attendance, academic results, calendar, fee summary, and assessment catalogue; professional layout, no placeholders
- **AI** — insights, assistant, and face-recognition attendance
- **Backups** — automatic, timestamped backups before changes

---

## Sample data & generated PDFs

A clean **sample** dataset is included (not real people):

- `sample_data/SMARTCLASS_AI_SAMPLE.xlsx` — sample roster in `01_Students` sheet (schema-compatible). Sample students: **Adil Khan**, Aleena Khan, Usman Ali, Ayesha Fatima, Zainab Noor. **Sample, not real.**
- `sample_data/classiq_sample_fees.db` — sample SQLite fee database (tuition + payments).
- `exports/samples/*.pdf` — **generated professional sample PDFs** (one per sample student):

| PDF | Sample student |
|---|---|
| `ClassIQ_Sample_Report_S01.pdf` | Adil Khan (S01) |
| `ClassIQ_Sample_Report_S02.pdf` | Aleena Khan (S02) |
| `ClassIQ_Sample_Report_S03.pdf` | Usman Ali (S03) |
| `ClassIQ_Sample_Report_S04.pdf` | Ayesha Fatima (S04) |
| `ClassIQ_Sample_Report_S05.pdf` | Zainab Noor (S05) |

Use the app's own **Full Student Report → PDF** on real data to produce production reports; these samples only demonstrate the layout.

---

## Tech stack

| Layer | Technology |
|---|---|
| Language | **Python 3** |
| UI | **Tkinter** (+ tkcalendar) |
| Data | **Pandas**, **openpyxl**, **SQLite** |
| PDF | **ReportLab**, **PyMuPDF** |
| Excel | **openpyxl** |
| OCR / Docs | **pytesseract**, **PyMuPDF** |
| AI / Vision | **insightface**, **OpenCV**, **scikit-image** (+ ONNX Runtime) |
| Backups | timestamped local backups |

---

## Project structure

```text
classiq-ai/
├── banner.svg
├── README.md
├── LICENSE
├── .gitignore
├── project.py                  # entry point
├── requirements.txt
├── app/
│   ├── ui/                     # Tkinter screens (dashboard, student, teacher, fee, reports…)
│   ├── security/               # auth, backups, fees, teacher access
│   ├── analytics/              # academic analytics
│   └── students/
├── sample_data/                # SAMPLE workbook + SAMPLE fee db (not real data)
└── exports/samples/            # generated sample PDFs
```

> Backups, virtual environments, `__pycache__`, real `data/`, `logs/`, face images, credentials, and large local binary artifacts are intentionally **not** included. See `.gitignore`.

---

## Getting started

```bash
# 1. virtual environment
python -m venv .venv
.\.venv\Scripts\Activate.ps1          # Windows
# source .venv/bin/activate           # macOS / Linux

# 2. dependencies
pip install -r requirements.txt

# 3. run
python project.py
```

- **Sample run:** point the app at `sample_data/SMARTCLASS_AI_SAMPLE.xlsx` and `sample_data/classiq_sample_fees.db`.
- Keep your real workbook/database in a local `data/` folder (git-ignored).
- **Never commit secrets, API keys, real student/teacher data, face images, or backups.**
- Face recognition requires a working OCR/vision stack; it is optional.

---

## Privacy & safety

- Sample data only; **no real PII**.
- No private emails, API keys, tokens, passwords, or credentials in this repo.
- Real data stays in a local `data/` folder; timestamped backups are kept locally.
- Teacher/student records are **deactivated, not hard-deleted**.
- Reports contain no `?` placeholders; missing values render as `Not recorded`.

---

## License

MIT — see [LICENSE](LICENSE).

## Author

**Muhammad Adil** — AI & Data Science, Karachi
[GitHub](https://github.com/adilkhattak42201-del) · [LinkedIn](https://www.linkedin.com/in/muhammad-adil-744b2a35a/)
