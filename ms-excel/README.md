# Advanced MS Excel — Complete Practical Guide (14 Practicals)

> **Complete 24-sheet workbook:** [`excel-sem-vi-complete.xlsx`](excel-sem-vi-complete.xlsx)
> **Individual PDFs (Practicals 2–8):** [`practicals/`](practicals/) *(Practicals 1 and 9–14 are included directly as sheets inside the workbook.)*

---

## Workbook Sheet Map (`excel-sem-vi-complete.xlsx`)
`IF statement` · `Nested IF` · `Salary calculation` · `wages` · `salary` · `marks` · `IT Cal` · `conditional FUNCTIONS` · `string func` · `date time functions` · `LOOKUP` · `vlookup example` · `hlookup ex2` · `HLOOKUP EXMAPLE` · `charts` · `solver` · `solver example` · `Goal Seek` · `scenario` · `scenario example` · `BEST` *(hidden)* · `WORST` *(hidden)* · `FILTERS` · `THEORY`

---

## Practical 1 — Student Grade Calculation (`Nested IF`)
- **Workbook sheets:** `IF statement`, `Nested IF`
- **Grading rule:** `90–100 → A`, `80–89 → B`, `70–79 → C`, `60–69 → D`, `0–59 → F`
- **Formula (`C13` dragged down to `C22`):**
  ```excel
  =IF(B13>=90,"A",IF(B13>=80,"B",IF(B13>=70,"C",IF(B13>=60,"D","F"))))
  ```
- **Basic `IF` Example (`IF statement` sheet):**
  - `DA` (60% of Basic): `=B11*60%`
  - `HRA` (10% if Basic > 35000, else 12%): `=IF(B11>35000,B11*10%,B11*12%)`

---

## Practical 2 — Salary Calculation (DA, HRA, PF, Gross & Net)
- **PDF:** [`practicals/tybcom-practical-02.pdf`](practicals/tybcom-practical-02.pdf) · **Workbook sheets:** `Salary calculation`, `salary`
- **Conditions:**
  - `DA` = 20% of Basic
  - `HRA` = 35% if Basic ≥ 30000; 25% if Basic ≥ 20000; 20% if Basic < 20000
  - `PF` = 12% of Basic
  - `Gross` = Basic + DA + HRA
  - `Net` = Gross − PF
- **Formulas (row 19, Basic in `C19`):**
  ```excel
  D19 (DA):    =C19*20%
  E19 (HRA):   =IF(C19>=30000,C19*35%,IF(C19>=20000,C19*25%,C19*20%))
  F19 (PF):    =C19*12%
  G19 (Gross): =SUM(C19:E19)
  H19 (Net):   =G19-F19
  ```
  > **Bug note:** In the `Salary calculation` sheet of `excel-sem-vi-complete.xlsx`, the middle `IF` branch mistakenly uses `C19*35%` instead of `C19*25%` (which gives Prachi `9625` instead of `6875`). The PDF and the corrected formula above use the right `25%`!
- **Extra sheet `salary` (`IF` + `SUMIF`):**
  - Allowance (1% if Salary ≤ 25000 else 2%): `=IF(C4<=25000,C4*1%,C4*2%)`
  - Bonus (20% if Salary > 30000 else 14%): `=IF(C4>30000,C4*20%,C4*14%)`
  - Total bonus where Salary < 25000: `=SUMIF(C4:C8,"<25000",E4:E8)` → `5740`

---

## Practical 3 — Wages & Income Tax Calculation (`IF` / Nested `IF`)
- **PDF:** [`practicals/tybcom-practical-03.pdf`](practicals/tybcom-practical-03.pdf) · **Workbook sheets:** `wages`, `IT Cal`
- **Wages (`D2:D6`, Hours in `B2`, Grade in `C2`):**
  ```excel
  =IF(C2="I",B2*500,IF(C2="II",B2*400,B2*200))
  ```
  *(Rates: Grade I = ₹500/hr, II = ₹400/hr, III = ₹200/hr)*
- **Income Tax Slabs (`IT Cal`, Taxable Income in `B14`):**
  - First ₹1,00,000: Nil · Next ₹60,000: 10% · Next ₹70,000: 20% · Excess: 30%
  - Surcharge: 3% of Income Tax if Taxable Income > ₹5,00,000
  ```excel
  C14 (Income Tax): =IF(B14<=100000,0,IF(B14<=160000,(B14-100000)*10%,IF(B14<=230000,60000*10%+(B14-160000)*20%,60000*10%+70000*20%+(B14-230000)*30%)))
  D14 (Surcharge):  =IF(B14>500000,C14*3%,0)
  E14 (Total Tax):  =C14+D14
  ```

---

## Practical 4 — Student Result Sheet (Total, Percentage, Result, Averages & Grade)
- **PDF:** [`practicals/tybcom-practical-04.pdf`](practicals/tybcom-practical-04.pdf) · **Workbook sheet:** `marks`
- **Formulas (row 10, 6 subjects in `B10:G10`, `AB` for absent):**
  ```excel
  H10 (Total):       =SUM(B10:G10)
  I10 (Percentage):  =H10*100/600                 (Format: 0.00)
  J10 (Result):      =IF(H10>=240,"PASS","FAIL")
  K10 (Grade):       =IF(H10>=450,"A",IF(H10>=360,"B",IF(H10>=300,"C","F")))
  B15 (Subj Avg):    =AVERAGEIF(B10:B14,">=0",B10:B14)   (excludes "AB")
  F16 (Highest Avg): =MAX(B15:G15)
  ```

---

## Practical 5 — Conditional Functions (`COUNTIF`, `SUMIF`, `AVERAGEIF`)
- **PDF:** [`practicals/tybcom-practical-05.pdf`](practicals/tybcom-practical-05.pdf) · **Workbook sheet:** `conditional FUNCTIONS`
- **Formulas:**
  - Count marks `< 35`: `=COUNTIF(B12:I12,"<35")` → `3`
  - Wildcards on fruits (`A21:G21`):
    - Ending with `"es"`: `=COUNTIF($A$21:$G$21,"*es")` → `3`
    - Ending with `"apple"`: `=COUNTIF($A$21:$G$21,"*apple")` → `2`
    - Containing `"ng"`: `=COUNTIF($A$21:$G$21,"*ng*")` → `2`
    - Containing `"b"`: `=COUNTIF($A$21:$G$21,"*b*")` → `1`
    - Exactly 5 chars: `=COUNTIF($A$21:$G$21,"?????")` → `1`
  - Sum marks `>= 35`: `=SUMIF(B46:I46,">=35")` → `334`
  - Avg Male / Female age: `=AVERAGEIF(B58:I58,"M",B59:I59)` → `24.4` · `=AVERAGEIF(B58:I58,"F",B59:I59)` → `23`
  - Avg excluding `"AB"`: `=AVERAGEIF(B67:J67,">=0",B67:J67)` → `43.5`

---

## Practical 6 — String Functions
- **PDF:** [`practicals/tybcom-practical-06.pdf`](practicals/tybcom-practical-06.pdf) · **Workbook sheet:** `string func`
| Function | Example | Output |
| :--- | :--- | :--- |
| `LEFT(text, n)` | `=LEFT("Commerce",3)` | `Com` *(default `n=1` → `C`)* |
| `RIGHT(text, n)` | `=RIGHT("Commerce",5)` | `merce` *(default `n=1` → `e`)* |
| `MID(text, start, n)` | `=MID("MUMBAI",3,3)` | `MBA` *(negative start → `#VALUE!`)* |
| `LEN(text)` | `=LEN(" PUNE")` | `5` *(spaces counted)* |
| `UPPER(text)` | `=UPPER("cOmMeRce")` | `COMMERCE` |
| `LOWER(text)` | `=LOWER("COMMERCE")` | `commerce` |
| `PROPER(text)` | `=PROPER("new delhi")` | `New Delhi` |
| `TRIM(text)` | `=TRIM("  TYBcom   CS  ")` | `TYBcom CS` |
| `FIXED(num, dec, no_commas)` | `=FIXED(1234.567,2)` | `1,234.57` |

---

## Practical 7 — Date & Time Functions
- **PDF:** [`practicals/tybcom-practical-07.pdf`](practicals/tybcom-practical-07.pdf) · **Workbook sheet:** `date time functions`
| Function | Example | Notes |
| :--- | :--- | :--- |
| `TODAY()` | `=TODAY()`, `=TODAY()+1`, `=TODAY()-7` | Current system date |
| `NOW()` | `=NOW()` | Current system date + time |
| `DATE(y,m,d)` | `=DATE(2013,23,25)` | Wraps to `11/25/2014` (`23 = 12 + 11`) |
| `TIME(h,m,s)` | `=TIME(25,0,0)` | Wraps to `1:00 AM` (`25 - 24 = 1`) |
| `DAY(date)` | `=DAY("3/1/2013")` | Returns day `1–31` |
| `WEEKDAY(date, type)` | `=WEEKDAY("1/12/2018",1)` | Day of week (`1=Sun..7=Sat`) |
| `DAYS360(s, e)` | `=DAYS360("01/01/2024","01/01/2026")` | `720` (360-day year basis) |
| `MONTH(date)` | `=MONTH("08-july-2018")` | `7` |
| `YEAR(date)` | `=YEAR("12/13/2013")` | `2013` |
| Extra in workbook | `COUNTA()`, `COUNTBLANK()`, `CORREL()` | Rows 70–77 of sheet |

---

## Practical 8 — Charts (Column, Pie & Line Diagram)
- **PDF:** [`practicals/tybcom-practical-08.pdf`](practicals/tybcom-practical-08.pdf) · **Workbook sheet:** `charts`
1. Yearly totals in `B22:D22`: `=SUM(B18:B21)` dragged across → `759`, `1126`, `835`.
2. **Column Chart:** Select `Total` row (`A22:D22`) → **Insert → Column Chart → 2-D Column**.
3. **Pie Chart (2010):** Select 2010 sales (`C18:C21`) → **Insert → Pie Chart → 2-D Pie**.
4. **Line Chart (2005 & 2015):** Select `B18:B21`, hold `Ctrl` (`⌘` on Mac), select `D18:D21` → **Insert → Line Chart → 2-D Line**.

---

## Practical 9 — `VLOOKUP` (Electricity Bill Example)
- **Workbook sheets:** `LOOKUP`, `vlookup example`
- **Slab table (`$H$2:$I$5`):** `0 → 2.6`, `100 → 5.62`, `300 → 7.2`, `500 → 9`
- **Formulas (Units in `B2`, Fixed in `E2`):**
  ```excel
  C2 (Rate):    =VLOOKUP(B2,$H$2:$I$5,2,TRUE)
  D2 (Charges): =B2*C2
  F2 (Bill):    =D2+E2
  ```
  *(Use **`$`** absolute references on `$H$2:$I$5` so the lookup range doesn't shift when dragged down!)*

---

## Practical 10 — `HLOOKUP` (Exact & Approximate Match)
- **Workbook sheets:** `hlookup ex2` (exact match), `HLOOKUP EXMAPLE` (approximate match)
- **Exact match (`hlookup ex2`, Grade in `B2`, table `$F$1:$J$3`):**
  ```excel
  C2 (HRA):   =HLOOKUP(B2,$F$1:$J$3,2,FALSE)
  D2 (Bonus): =HLOOKUP(B2,$F$1:$J$3,3,FALSE)
  ```
- **Approximate match (`HLOOKUP EXMAPLE`, Marks in `B2`, table `$F$1:$J$3`):**
  ```excel
  C2 (Grade): =HLOOKUP(B2,$F$1:$J$3,2,TRUE)
  D2 (Div):   =HLOOKUP(B2,$F$1:$J$3,3,TRUE)
  ```

---

## Practical 11 — Solver (What-If Analysis)
- **Workbook sheets:** `solver`, `solver example`
- **Enable Solver:** **File → Options → Add-ins → Manage: Excel Add-ins → Go → check `Solver Add-in` → OK** (appears under **Data → Solver**).
- **Example 1 (`solver` — target ₹5,00,000):** `Sales = Price × Units` (`=B19*C19`), Total `=SUM(D19:D21)` → **Set Objective:** `D22`, **Value Of:** `500000`, **By Changing Variable Cells:** `C19:C21` → **Solve**.
- **Example 2 (`solver example` — target ₹1,00,00,000):** **Set Objective:** `D17`, **Value Of:** `10000000`, **By Changing:** `C15:C16` → **Solve**.

---

## Practical 12 — Goal Seek (Education Savings Target)
- **Workbook sheet:** `Goal Seek`
- **Projected 2020 cost:** `Fees = B2*1.50`, `Hostel = B3*1.25`, `Food = B4*1.50`, `Misc = B5*1.30`, `Total = SUM(C2:C5)` → `3,69,250`.
- **Savings cell formula (`C8`):** `=A8*12*6` (`A8` = monthly savings over 6 years).
- **Steps:** **Data → What-If Analysis → Goal Seek** → **Set cell:** `C8`, **To value:** `450000`, **By changing cell:** `A8` → **OK** → returns **`6250`** per month.

---

## Practical 13 — AutoFilter
- **Workbook sheet:** `FILTERS`
- Select table `A1:D9` → **Data → Filter**:
  1. Region = West: `Region` dropdown → **Text Filters → Equals → `West`**
  2. Sales > 40000: `Sales` dropdown → **Number Filters → Greater Than → `40000`**
  3. Name contains `"i"`: `Name` dropdown → **Text Filters → Contains → `i`**

---

## Practical 14 — Scenario Manager
- **Workbook sheets:** `scenario`, `scenario example` *(plus hidden `BEST` & `WORST`)*
- **Total formula (`B8`):** `=SUM(B2:B7)` → Most likely = `1,14,000`.
- **Steps:** **Data → What-If Analysis → Scenario Manager → Add**:
  - **`Best Scenario`** (changing `B2:B7`): `B3=5000`, `B4=18000`, `B5=4000`
  - **`Worst Scenario`** (changing `B2:B7`): `B2=80000`, `B3=9000`, `B6=10000`
  - Click **Summary…** → Result cell: `B8` → **OK**.
