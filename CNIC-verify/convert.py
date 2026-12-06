"""Usage: python convert_excel_to_json.py students.xlsx
Reads your Excel sheet and writes student.json (only the 7 fields the site shows)."""
import sys, json
import pandas as pd

src = sys.argv[1] if len(sys.argv) > 1 else "Workbook1.xlsx"
df = pd.read_excel(src, dtype=str).fillna("")
df.columns = [str(c).strip() for c in df.columns]

MAP = {  # json key : Excel column header
    "name": "First Name",
    "father": "Last Name / Father Name",
    "cnic": "CNIC / B-Form",
    "gender": "Gender",
    "phone": "Contact No",
    "sport": "Sport",
    "institution": "Institution Name",
}
missing = [c for c in MAP.values() if c not in df.columns]
if missing:
    sys.exit(f"Missing columns in Excel: {missing}\nFound: {list(df.columns)}")

rows = [{k: str(r[c]).strip() for k, c in MAP.items()} for _, r in df.iterrows()]
rows = [r for r in rows if r["cnic"]]
with open("student.json", "w", encoding="utf-8") as f:
    json.dump(rows, f, ensure_ascii=False, indent=2)
print(f"Wrote {len(rows)} students to student.json")