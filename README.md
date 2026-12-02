<p align="center">
  <img src="banner.svg" width="100%" alt="ClassIQ AI â€” institution management system with AI" />
</p>

# ClassIQ AI

**ClassIQ AI** is a desktop **institution / school management system** with AI features, built in **Python** (Tkinter UI). It manages students, attendance, assessments, teachers, fees, academic calendar, and generates professional PDF reports.

> This repository ships **sample data only**. No real student, teacher, or patient records, no face images, no credentials, no API keys.

---

## Overview

ClassIQ helps schools, clinics, and academies run day-to-day operations from one app:

- **Students** â€” roster, profiles, promotion, activation/deactivation (nothing is hard-deleted)
- **Attendance** â€” manual + camera/face attendance
- **Assessments** â€” tests, exams, marks, subject-wise records, assignment tracking
- **Fees** â€” structures, per-student records, payments, due dates, receipts/reminders
- **Teachers** â€” records + role-based access; teacher records are deactivated, not hard-deleted
- **Reports** â€” **full student report (PDF)** with personal details, attendance, academic results, calendar, fee summary, and assessment catalogue; professional layout, no placeholders
- **AI** â€” insights, assistant, and face-recognition attendance
- **Backups** â€” automatic, timestamped backups before changes

---

## Sample data & generated PDFs

A clean **sample** dataset is included (not real people):

- `sample_data/SMARTCLASS_AI_SAMPLE.xlsx` â€” sample roster in `01_Students` sheet (schema-compatible). Sample students: **Adil Khan**, Aleena Khan, Usman Ali, Ayesha Fatima, Zainab Noor. **Sample, not real.**
- `sample_data/classiq_sample_fees.db` â€” sample SQLite fee database (tuition + payments).
- `exports/samples/*.pdf` â€” **generated professional sample PDFs** (one per sample student):

| PDF | Sample student |
|---|---|
| `ClassIQ_Sample_Report_S01.pdf` | Adil Khan (S01) |
| `ClassIQ_Sample_Report_S02.pdf` | Aleena Khan (S02) |
| `ClassIQ_Sample_Report_S03.pdf` | Usman Ali (S03) |
| `ClassIQ_Sample_Report_S04.pdf` | Ayesha Fatima (S04) |
| `ClassIQ_Sample_Report_S05.pdf` | Zainab Noor (S05) |

Use the app's own **Full Student Report â†’ PDF** on real data to produce production reports; these samples only demonstrate the layout.

---


## Screenshots

Real **dashboard screenshots** (no student data). Click to enlarge. *(Images are for viewing; sample data only.)*

| Preview | Window |
|---|---|
| ![assessment histry](screenshots/assessment%20histry.png) | assessment histry |
| ![assessment](screenshots/assessment.png) | assessment |
| ![attedence managment](screenshots/attedence%20managment.png) | attedence managment |
| ![ClassIQ AI Dashboard Analytics](screenshots/ClassIQ%20AI%20Dashboard%20Analytics.png) | ClassIQ AI Dashboard Analytics |
| ![exam 1](screenshots/exam_combined_1.png) | exam 1 |
| ![fee 1](screenshots/fee_combined_1.png) | fee 1 |
| ![fee 2](screenshots/fee_combined_2.png) | fee 2 |
| ![fee 3](screenshots/fee_combined_3.png) | fee 3 |
| ![fee 4](screenshots/fee_combined_4.png) | fee 4 |
| ![marksheet app](screenshots/marksheet_app_combined.png) | marksheet app |
| ![marksheet full page](screenshots/marksheet_full_page.png) | marksheet full page |
| ![report management](screenshots/report%20management.png) | report management |
| ![student managment 360 3](screenshots/student%20managment%20360%203.png) | student managment 360 3 |
| ![student managment 360 4](screenshots/student%20managment%20360%204.png) | student managment 360 4 |
| ![student managment 360 2](screenshots/student%20managment%20360_2.png) | student managment 360 2 |
| ![student managment 3601](screenshots/student%20managment%203601.png) | student managment 3601 |
| ![student managment](screenshots/student%20managment.png) | student managment |
| ![teacher 1](screenshots/teacher_combined_1.png) | teacher 1 |
| ![teacher 2](screenshots/teacher_combined_2.png) | teacher 2 |
| ![teacher 3](screenshots/teacher_combined_3.png) | teacher 3 |

## Dashboard windows

A professional preview card for **every ClassIQ dashboard window** is in **[docs/SCREENSHOTS.md](docs/SCREENSHOTS.md)** (`docs/modules/*.svg`). No real student data in previews; capture your own screenshots on **sample** data only.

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
â”œâ”€â”€ banner.svg
â”œâ”€â”€ README.md
â”œâ”€â”€ LICENSE
â”œâ”€â”€ .gitignore
â”œâ”€â”€ project.py                  # entry point
â”œâ”€â”€ requirements.txt
â”œâ”€â”€ app/
â”‚   â”œâ”€â”€ ui/                     # Tkinter screens (dashboard, student, teacher, fee, reportsâ€¦)
â”‚   â”œâ”€â”€ security/               # auth, backups, fees, teacher access
â”‚   â”œâ”€â”€ analytics/              # academic analytics
â”‚   â””â”€â”€ students/
â”œâ”€â”€ sample_data/                # SAMPLE workbook + SAMPLE fee db (not real data)
â””â”€â”€ exports/samples/            # generated sample PDFs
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
python -m app.ui.dashboard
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

MIT â€” see [LICENSE](LICENSE).

## Author

**Muhammad Adil** â€” AI & Data Science, Karachi
[GitHub](https://github.com/adilkhattak42201-del) Â· [LinkedIn](https://www.linkedin.com/in/muhammad-adil-744b2a35a/)
