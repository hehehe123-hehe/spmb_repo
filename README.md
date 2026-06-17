# SPMB Jabar — Klasemen (Ranking) Downloader
 
A simple script to fetch school admission ranking data (klasemen) from West Java's SPMB (school admissions) system, and save it as a clean, easy-to-analyze Excel file.
 
## Background
 
This small project started from personal curiosity. A family member was marked as **not admitted** in the SPMB application at their target school. The natural question that followed: out of the many available admission **tracks** (Affirmation, Achievement, Transfer, Zoning/Residency, etc.), which tracks might still be realistically **possible** to try for a re-application?
 
The official SPMB Jabar website displays ranking data online, but it's paginated and not practical to analyze directly — for example, to see things like:
- The cutoff score (passing grade) for each track
- Which tracks still have less competitive quotas
- Where a student ranks compared to others in the same district
 
Rather than manually copying data across dozens of pages, this script pulls the entire dataset through the public API that the website itself uses, then compiles it into a single Excel file that's much easier to read and compare across tracks.
 
## Features
 
- Fetches the complete ranking dataset (automatically handles pagination)
- Clean Excel output: colored headers, "passed" rows highlighted
- Extra summary sheet with key stats (total applicants, quota, passed/not passed)
- No hardcoded school ID — works for any school in the SPMB Jabar system
 
## Usage
 
### Via Google Colab (easiest, no local installation needed)
 
1. Open a new notebook on [Google Colab](https://colab.research.google.com)
2. Upload `download_spmb.py`, or paste its contents into a cell
3. Run:
   ```python
   !pip install requests openpyxl -q
   !python download_spmb.py
   ```
4. When prompted, enter the **School ID** — found in the school's page URL on the SPMB Jabar site:
   ```
   https://spmb.jabarprov.go.id/sekolah/<SCHOOL_ID>
   ```
5. Download the result:
   ```python
   from google.colab import files
   files.download("klasemen_spmb_jabar.xlsx")
   ```
 
### Via local machine
 
```bash
pip install requests openpyxl
python download_spmb.py
```
 
## Important Note — Data Privacy
 
This ranking data contains **real student names and NISN (national student ID numbers)** — personal data (PII). Output files (`.xlsx`, `.csv`, etc.) are **excluded from this repository** via `.gitignore` and should never be committed. Please don't share downloaded result files publicly without removing or anonymizing personal data first.
 
This script only retrieves data that is already publicly displayed on the official SPMB Jabar website (public data, not behind a login) — it simply reorganizes it into a more readable format.
 
## Disclaimer
 
This project was built for personal, non-commercial use to better understand admission standing. It is not an official tool of the West Java Education Office or the SPMB admissions committee.
