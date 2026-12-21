# BEU Marks Percentage Lookup

A simple webpage + Node.js backend that reads your Excel (`.xlsx` / `.xls`) or `.csv` result sheets from `data/` and calculates a student's percentage from **Registration Number** and **Semester**.

## Run

```powershell
npm install
npm start
```

Open `http://localhost:3000`.

## Adding More Semesters

Just drop any `.xlsx`, `.xls`, or `.csv` file into the `data/` folder — the server automatically detects and reloads files without needing a restart.

Supported formats:
1. **BEU portal CSV exports** containing `tables_json` (like `data/BEU_6th_Semester_Results.csv`).
   - Reads the authoritative `Registration No:` from inside `tables_json` (handles outer-column shifts).
   - Infers Practical maximum marks (`50` vs `100`) using ESE/IA/Total and BEU grade bands.
2. **Standard Excel/CSV sheets** with columns such as:
   - `registration_number` (or `reg_no`, `regno`, `roll`)
   - `semester` (or `sem` — or inferred from filename like `sem5.xlsx`)
   - `obtained_marks` (or `total_obtained`, `obtained`, `marks`)
   - `max_marks` (or `total_maximum`, `maximum`, `total_marks`)
   - Optional: `student_name`, `college_name`, `course_name`, `sgpa`, `cgpa`, `remarks`, `percentage`
