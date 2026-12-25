# Party Advance — Excel Power Query & Power Pivot Reporting Project

This project transforms the raw ERP export in [On_Account_Party_Outstanding_Summary_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Input/On_Account_Party_Outstanding_Summary_Report.xlsx) into an automated, interactive Microsoft Excel MIS workbook ([Party_Advance_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Output/Party_Advance_Report.xlsx)) built **100% inside Microsoft Excel** using **Power Query**, **Power Pivot (Data Model + DAX)**, **PivotTables**, **Slicers**, **Worksheet Formulas**, and **Conditional Formatting**.

> **For Students & First-Time MIS Builders:** See [guide.md](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/guide.md) for a beginner-friendly, step-by-step walkthrough explaining *what* every formula/click does and *why* each design choice is made.

---

## 1. Project Files & Folder Structure

| Item | Path | Description |
|---|---|---|
| Raw Input Workbook | [On_Account_Party_Outstanding_Summary_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Input/On_Account_Party_Outstanding_Summary_Report.xlsx) | ERP FIFO party outstanding export (3 sheets) |
| Final Output Workbook | [Party_Advance_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Output/Party_Advance_Report.xlsx) | Final Excel MIS report with 5 visible report sheets + 1 hidden staging sheet |
| Student Walkthrough | [guide.md](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/guide.md) | Detailed beginner guide explaining every formula, PivotTable, and slicer |
| Reference PDFs | `CUSTOMER REPORT.pdf`, `VENDOR REPORT.pdf`, `EMPLOYEE REPORT.pdf`, `RETAIL & ECOMMERCE.pdf`, `GRAND SUMMERY.pdf` | Visual layout and total verification specifications |

---

## 2. Input File Survey (`On_Account_Party_Outstanding_Summary_Report.xlsx`)

The input workbook contains **3 sheets**:
1. **`Main`** — Report title (`On Account Party Outstanding Summary Report`), company header (`SMJ VENTURE PRIVATE LIMITED`), and purpose note (FIFO party-wise outstanding based on voucher dates).
2. **`Search Criteria`** — Run parameters used by the ERP export (`Transaction Site`, `Group By`, `Outstanding as Per = Voucher Date`, `As On Date = 16/12/2026`, `Base Currency = Rupee`, `Time Stamp = Wed 16/12/2026 at 12:14:15 PM IST` in `B9`).
3. **`On Account Party Outstanding Su`** — The transactional dataset containing **254 total rows**:
   - **Row 1:** Header row (`9` columns, `A1:I1`)
   - **Rows 2–252:** **251 valid party outstanding records**
   - **Row 253:** Blank separator row
   - **Row 254:** ERP grand-total summary row (`-8,507,726.57` in column `H`, blank in `A:G` and `I`) — must be filtered out in Power Query so totals are not double-counted.

### 2.1 Top 5 Head Rows (`On Account Party Outstanding Su`, Rows 2–6)

| Accounting site | Party Category | Party Group | Party Type | Party Code | Party Description | Account Description | Outstanding Amount | OverDue Days |
|---|---|---|---|---|---|---|---|---|
| `SMJ_AMTA` | `DISTRIBUTOR` | `AGARBATTI_CAMPHOR` | `Supplier/Customer` | `P0396` | `SHRI GUPTA STORES, Kolkata` | `SUNDRY DEBTORS` | `31,358.00` | `18` |
| `SMJ_AMTA` | `DISTRIBUTOR` | `AGARBATTI_CAMPHOR` | `Supplier/Customer` | `P0466` | `AR ENTERPRISE,Sankrail` | `SUNDRY DEBTORS` | `8,240.00` | `1` |
| `SMJ_AMTA` | `MANUFACTURER` | `VENT PLUG_B2B` | `Supplier/Customer` | `P0009` | `ACTION BATTERIES PRIVATE LIMITED, Jalandhar` | `SUNDRY DEBTORS` | `474,756.00` | `120` |
| `SMJ_AMTA` | `MANUFACTURER` | `VENT PLUG_B2B` | `Supplier/Customer` | `P0019` | `AMARA RAJA ENERGY & MOBILITY LIMITED` | `SUNDRY DEBTORS` | `9,686,785.00` | `22` |
| `SMJ_AMTA` | `MANUFACTURER` | `VENT PLUG_B2B` | `Supplier/Customer` | `P0064` | `EMARK ENERGISERS PRIVATE LIMITED, Gujarat` | `SUNDRY DEBTORS` | `349,065.00` | `1364` |

### 2.2 Complete Column Survey (Purpose & Unique Categorical Values)

| Col | Column Name | Type | Purpose / Why This Column Is Present | Unique Values (Categorical Survey across 251 rows) |
|---|---|---|---|---|
| `A` | `Accounting site` | Categorical (Text) | Identifies the plant, factory, or accounting unit where the balance is recorded so management can track receivables/advances by branch. | **5 unique:** `SMJ_AMTA`, `SMJ_BRLI`, `SMJ_KDP`, `SMJ_KDP_U2`, `SMJ_KDP_U3` |
| `B` | `Party Category` | Categorical (Text) | Sub-classifies the commercial role or trade channel of the party (e.g., `DISTRIBUTOR`, `MANUFACTURER`, `CREDIT CARD`, `AMTA_EMPLOYEE`) for granular operational filtering. | **27 unique:** `AMAZON`, `AMTA_EMPLOYEE`, `AMTA_SC_EMPLOYEE`, `AMTA_SUBCON`, `B2C`, `BANK`, `COURIER`, `CREDIT CARD`, `DISTRIBUTOR`, `EXPORT`, `HOTEL`, `IMPORT`, `KDP_SC_EMPLOYEE`, `KDP_SUBCON`, `KDP_U2_EMPLOYEE`, `KDP_U3_EMPLOYEE`, `LAND LORD`, `MANUFACTURER`, `MISCELLANEOUS`, `POWER_FUEL`, `PRINTER`, `RETAILER`, `SERVICE PROVIDER`, `SUPER STOCKIST`, `TRANSPORTER`, `WHOLESALE-RETAIL`, `WHOLESELLER` |
| `C` | `Party Group` | Categorical (Text) | **Primary business-segment classification.** Determines whether a row belongs to Customers, Vendors, Employees, or Retail & E-Commerce. | **15 unique:** `AGARBATTI_CAMPHOR`, `CMPH_SS`, `CUST_MISC`, `ECOMMERCE`, `EMPLOYEE`, `RETAIL - CUSTOMER`, `TOOL ROOM`, `VENDOR - AGBT`, `VENDOR - CAMPHOR`, `VENDOR - MISC`, `VENDOR - SOFTWARE_IT`, `VENDOR - TOOLROOM`, `VENDOR - TRANSPORT_FORWADER`, `VENDOR - VP`, `VENT PLUG_B2B` |
| `D` | `Party Type` | Categorical (Text) | High-level ERP master flag. *(Note: `Supplier/Customer` mixes both customers and most vendors, so `Party Group`—not `Party Type`—is used to split reports.)* | **3 unique:** `Employee` (45 rows), `Supplier/Customer` (202 rows), `Transporter` (4 rows) |
| `E` | `Party Code` | Identifier (Text) | Unique ERP ledger ID for each party (`P...` for external parties/wallets, `E-E...` for employees). Required alongside `Party Description` to identify distinct accounts. | **242 unique codes** across 251 rows *(7 parties appear twice under different `Account Description` / `OverDue Days`)* |
| `F` | `Party Description` | Identifier (Text) | Full legal/display name and city/branch of the party or employee shown in reports. | **242 unique names** across 251 rows |
| `G` | `Account Description` | Categorical (Text) | Accounting general-ledger (GL) control head under which the outstanding/advance sits. Drives the row axis of `Grand Summary`. | **11 unique:** `EMPLOYEES (O/S) - AMTA`, `EMPLOYEES (O/S) - KDPA`, `LOAN MISCELLANEOUS`, `LOAN STAFF - AMTA`, `LOAN STAFF - KDPA`, `LOAN WORKERS - AMTA`, `LOAN WORKERS - KDPA`, `RENT (O/S) - BORALI`, `SUNDRY CREDITORS FOR GOODS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`, `SUNDRY DEBTORS` |
| `H` | `Outstanding Amount` | Numeric (Decimal) | Net FIFO outstanding balance in INR (`₹`). Positive (`> 0`) = receivable / advance paid / debit balance (`Amount +`); Negative (`< 0`) = payable / customer advance received / credit balance (`Amount -`). | Numeric measure *(not listed categorically)* |
| `I` | `OverDue Days` | Numeric (Integer) | Number of days elapsed since voucher date as of `16/12/2026`. Used to build aging buckets (`Day Range`, `Day Range 90`, and `<90 D` / `>90 D` columns). | Numeric metric *(not listed categorically)* |

---

## 3. Output Architecture: How Data Flows From Power Query & Power Pivot Into the 5 Sheets

Before creating the 5 report tabs, the workbook pulls and models the raw data in two stages:

### Stage A: Power Query (Extract, Clean & Segment)

1. **`PQ_SearchCriteria` (Loaded to `Data_Staging!A1` as `tblSearchCriteria`)**
   - Reads `Search Criteria` sheet, drops blank/header rows, renames columns to `Criterion` and `Value`.
   - **M Code:**
   ```powerquery
   let
       Source = Excel.Workbook(File.Contents("c:\Users\ASUS\Desktop\MIS Project\Test PQ\Party Advance\Input\On_Account_Party_Outstanding_Summary_Report.xlsx"), null, true),
       Sheet = Source{[Item="Search Criteria",Kind="Sheet"]}[Data],
       Filtered = Table.SelectRows(Sheet, each [Column1] <> null and [Column1] <> "" and [Column1] <> "Search Criteria"),
       Renamed = Table.RenameColumns(Filtered, {{"Column1", "Criterion"}, {"Column2", "Value"}}),
       Kept = Table.SelectColumns(Renamed, {"Criterion", "Value"}),
       Typed = Table.TransformColumnTypes(Kept, {{"Criterion", type text}, {"Value", type text}})
   in
       Typed
   ```

2. **`PQ_Master_Outstanding` (Connection-Only Base Query)**
   - Reads `On Account Party Outstanding Su`, promotes headers, removes blank/total rows (`[Accounting site] <> null and [Accounting site] <> ""`), enforces types, renames `Accounting site` → `Site`, `Party Group` → `Group`, `Party Category` → `Category`, `Party Code` → `Code`, `Party Description` → `Name`, `OverDue Days` → `DD`, and creates 3 calculated columns used by Slicers:
     - **`Day Range`**:
       ```powerquery
       if [DD] <= 30 then "1. <30 Days"
       else if [DD] <= 60 then "2. >30 to <60 Days"
       else if [DD] <= 120 then "3. >60 to <120 Days"
       else if [DD] <= 180 then "4. >120 to <180 Days"
       else "5. >180 Days"
       ```
     - **`Day Range 90`**:
       ```powerquery
       if [DD] <= 90 then "< 90 Days" else "> 90 Days"
       ```
     - **`(+ -)`**:
       ```powerquery
       if [Outstanding Amount] >= 0 then "( + )" else "( - )"
       ```

3. **4 Referenced Report Queries (Loaded to `Data_Staging` & Added to Power Pivot Data Model)**
   Each query references `PQ_Master_Outstanding` (no duplicated cleaning steps) and filters `[Group]`:
   - **`PQ_Customer`** → `Data_Staging!D1` (`tblCustomer`, 82 rows):
     `Table.SelectRows(PQ_Master_Outstanding, each List.Contains({"AGARBATTI_CAMPHOR", "CMPH_SS", "CUST_MISC", "RETAIL - CUSTOMER", "TOOL ROOM", "VENT PLUG_B2B"}, [Group]))`
   - **`PQ_Employee`** → `Data_Staging!R1` (`tblEmployee`, 49 rows):
     `Table.SelectRows(PQ_Master_Outstanding, each [Group] = "EMPLOYEE")`
   - **`PQ_Retail_Ecommerce`** → `Data_Staging!AF1` (`tblRetailEcom`, 10 rows):
     `Table.SelectRows(PQ_Master_Outstanding, each List.Contains({"ECOMMERCE", "RETAIL - CUSTOMER"}, [Group]))`
   - **`PQ_Vendor`** → `Data_Staging!AT1` (`tblVendor`, 118 rows):
     `Table.SelectRows(PQ_Master_Outstanding, each Text.StartsWith([Group], "VENDOR"))`
   - **`PQ_Dim_Customer_Account`** → `Data_Staging!BI1` (`tblDimCustAcct`, 3 rows, loaded to Data Model):
     Dimension table supplying all valid Customer `Account Description` slicer options (`SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`) so the `Account Description` slicer on `Customer Report` includes all three ledger heads even when `SUNDRY CREDITORS FOR GOODS` / `SUNDRY CREDITORS FOR SERVICE AND EXPENSES` currently have zero rows in `tblCustomer`.

   *(The `Data_Staging` sheet is hidden via `xlSheetHidden` so only the 5 report sheets are visible to report consumers.)*

### Stage B: Power Pivot Data Model, Relationship & 20 DAX Measures

All 5 model tables (`tblCustomer`, `tblVendor`, `tblEmployee`, `tblRetailEcom`, `tblDimCustAcct`) live inside `ThisWorkbookDataModel`, with a **1-to-Many relationship** linking `tblDimCustAcct[Account Description]` (`1`) → `tblCustomer[Account Description]` (`*`). Instead of summing positive and negative balances together (which would cancel out receivables against customer advances), **DAX measures** isolate positive (`Amount +`) and negative (`Amount -`) balances cleanly:

| Table | Measure Name | DAX Formula | Used On |
|---|---|---|---|
| `tblCustomer` | `Cust_Amt_Pos` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0)` | `Customer Report` |
| `tblCustomer` | `Cust_Amt_Neg` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0)` | `Customer Report` |
| `tblCustomer` | `Cust_Pos_LE90` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0, tblCustomer[DD] <= 90)` | `Grand Summary` |
| `tblCustomer` | `Cust_Pos_GT90` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0, tblCustomer[DD] > 90)` | `Grand Summary` |
| `tblCustomer` | `Cust_Neg_LE90` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0, tblCustomer[DD] <= 90)` | `Grand Summary` |
| `tblCustomer` | `Cust_Neg_GT90` | `CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0, tblCustomer[DD] > 90)` | `Grand Summary` |
| `tblVendor` | `Vend_Amt_Pos` / `Vend_Amt_Neg` | Same `> 0` and `< 0` formulas on `tblVendor` | `Vendor Report` |
| `tblVendor` | `Vend_Pos_LE90`, `Vend_Pos_GT90`, `Vend_Neg_LE90`, `Vend_Neg_GT90` | Same 4 `DD <= 90` / `DD > 90` formulas on `tblVendor` | `Grand Summary` |
| `tblEmployee` | `Emp_Amt_Pos` / `Emp_Amt_Neg` | Same `> 0` and `< 0` formulas on `tblEmployee` | `Employee Report` |
| `tblEmployee` | `Emp_Pos_LE90`, `Emp_Pos_GT90`, `Emp_Neg_LE90`, `Emp_Neg_GT90` | Same 4 `DD <= 90` / `DD > 90` formulas on `tblEmployee` | `Grand Summary` |
| `tblRetailEcom` | `Retail_Amt_Pos` / `Retail_Amt_Neg` | Same `> 0` and `< 0` formulas on `tblRetailEcom` | `Retail & Ecommerce` |

---

## 4. Per-Sheet Build Specifications (Every Formula, PivotTable, Format & Slicer)

> **Note:** The reports use **tabular Data Model PivotTables** (not PivotCharts) paired with dynamic Excel header cards and Slicers, matching the exact PDF layouts.

### 4.1 Sheet 1: `Grand Summary`

1. **Gridlines:** Off (**View → uncheck Gridlines**).
2. **Header Cells (Row 1):**
   - `A1:C1` (Merged): `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))` → displays `Wed 16/12/2026 at 12:14:15 PM IST`.
   - `G1:I1` (Merged): `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")`.
3. **Section Banners (Row 2):**
   - `A2:E2` (Merged): `VENDOR` | `G2:K2` (Merged): `CUSTOMER` | `M2:Q2` (Merged): `EMPLOYEE` (grey-beige `#D9E0E6` fill, bold centered).
4. **Three Side-by-Side PivotTables (Row 3):**

| Section | Anchor Cell | PivotTable Name | Data Model Table | Row Field | Value Fields (Caption → DAX Measure) | Row Shading & Number Format |
|---|---|---|---|---|---|---|
| **VENDOR** | `A3` (`A3:E7`) | `PT_GS_Vend` | `tblVendor` | `Account Description` | `Amt + (<90 D)` → `Vend_Pos_LE90`<br>`Amt + (>90 D)` → `Vend_Pos_GT90`<br>`Amt - (<90 D)` → `Vend_Neg_LE90`<br>`Amt - (>90 D)` → `Vend_Neg_GT90` | Soft blue `#DDEBF7`; Indian comma format:<br>`+`: `[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;#,##0`<br>`-`: `[<=-10000000]-##\,##\,##\,##0;[<=-100000]-##\,##\,##0;#,##0` |
| **CUSTOMER** | `G3` (`G3:K4`) | `PT_GS_Cust` | `tblCustomer` | `Account Description` | `Amt + (<90 D)` → `Cust_Pos_LE90`<br>`Amt + (>90 D)` → `Cust_Pos_GT90`<br>`Amt - (<90 D)` → `Cust_Neg_LE90`<br>`Amt - (>90 D)` → `Cust_Neg_GT90` | Soft blue `#DDEBF7`; same Indian comma format |
| **EMPLOYEE** | `M3` (`M3:Q11`) | `PT_GS_Emp` | `tblEmployee` | `Account Description` | `Amt + (<90 D)` → `Emp_Pos_LE90`<br>`Amt + (>90 D)` → `Emp_Pos_GT90`<br>`Amt - (<90 D)` → `Emp_Neg_LE90`<br>`Amt - (>90 D)` → `Emp_Neg_GT90` | Light grey `#EDEDED`; format `0` |

5. **PivotTable Settings (all 3):** Tabular Form, Subtotals Off, Grand Totals Off (Rows & Columns), `+/-` Buttons Off, Row 3 header dark charcoal (`#222B35`) with white bold text.

---

### 4.2 Sheets 2–5: Detail Report Sheets (`Customer Report`, `Vendor Report`, `Employee Report`, `Retail & Ecommerce`)

All 4 detail sheets share the same formula structure, PivotTable layout, conditional formatting, and 7-slicer grid, pointed at their respective Data Model table:

#### A. Header & Dynamic Total Cells (Rows 1–2)

| Cell(s) | Exact Formula / Value | Purpose & Number Format |
|---|---|---|
| `A1:C1` (Merged) | `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))` | Pulls the ERP extract timestamp from Power Query table `tblSearchCriteria`. |
| `D1:F1` (Merged) | `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")` | Shows the date/time the workbook was last refreshed/recalculated. |
| `G1:H1` (Merged) | `Outstanding Amount :` | Dark charcoal (`#222B35`) banner above the two dynamic KPI totals. |
| `G2` | `=SUBTOTAL(9,G4:G1000)` | Sums all visible `Amount +` rows in the PivotTable; updates automatically on any Slicer click.<br>Format: `[>=10000000]"₹ "* ##\,##\,##\,##0;[>=100000]"₹ "* ##\,##\,##0;"₹ "* #,##0` |
| `H2` | `=SUBTOTAL(9,H4:H1000)` | Sums all visible `Amount -` rows in the PivotTable; updates automatically on any Slicer click.<br>Base format: `[<=-10000000]"₹ "* -##\,##\,##\,##0;[<=-100000]"₹ "* -##\,##\,##0;"₹ "* #,##0`<br>Conditional Format (`Cell Value > -99999.99`): `[<0]"₹ "* -#,##0;"₹ "* 0` (ensures `₹ -9,392` and `₹ -3,492` place the `-` after `₹`). |

#### B. PivotTable Setup (Anchored at `A3`)

- **Rows (in exact order):** `Site` (`A`), `Group` (`B`), `Category` (`C`), `Code` (`D`), `Name` (`E`), `DD` (`F`)
- **Values (in Columns `G` & `H`):** `<Prefix>_Amt_Pos` (Caption: `Amount +`) and `<Prefix>_Amt_Neg` (Caption: `Amount -`), Number Format: `General`
- **PivotTable Options:** Tabular Form (`RowAxisLayout(1)`), Repeat All Item Labels (`RepeatAllLabels(2)`), Subtotals Off on all 6 row fields, Grand Totals Off (Rows & Columns), `+/-` Buttons Off.

#### C. Conditional Formatting Rules (Dynamic on Filtered Rows)

1. **Dynamic Row Borders (`A4:H500`, `A4` active):** Formula `=LEN($A4)>0` → thin `#BFBFBF` borders, **`Stop If True` unchecked**.
2. **Dynamic Green Column Shading (`G4:H500`, `G4` active):** Formula `=LEN($A4)>0` → light green fill `#E2EFDA`, **`Stop If True` unchecked**.
3. **OverDue Days Heat Map (`F4:F<last_row>`):** 3-Color Scale (`Lowest` = `#FFFFFF`, `50th Percentile` = `#C6E5B4` soft green, `Highest` = `#FFC066` warm amber).

#### D. Per-Sheet Specifics & 7 Slicers (Positioned Starting at Column `J`)

Every detail sheet has **7 Slicers** arranged in a 2-tier dashboard grid to the right of Column `H`:
- **Tier 1 (Row 1 top):** `Site` | `(+ -)` (`2` columns)
- **Tier 2 (below Tier 1):** `Group` | `Category` | `Day Range` (above `Day Range 90`) | `Account Description`

| Sheet Name | PivotTable Name | Data Model Table | Measures (`Amount +`, `Amount -`) | `Site` Slicer Columns | Verified `G2` (`Amount +`) | Verified `H2` (`Amount -`) |
|---|---|---|---|---|---|---|
| **`Customer Report`** | `PT_Cust` | `tblCustomer` *(+ `tblDimCustAcct` for `Account Description` slicer)* | `Cust_Amt_Pos`, `Cust_Amt_Neg` | `2` (`SMJ_AMTA`, `SMJ_KDP`) | `₹ 1,52,57,350` | `₹ -36,25,167` |
| **`Vendor Report`** | `PT_Vend` | `tblVendor` | `Vend_Amt_Pos`, `Vend_Amt_Neg` | `3` (`SMJ_AMTA`, `SMJ_BRLI`, `SMJ_KDP`) | `₹ 40,57,904` | `₹ -2,45,33,056` |
| **`Employee Report`** | `PT_Emp` | `tblEmployee` | `Emp_Amt_Pos`, `Emp_Amt_Neg` | `2` (`SMJ_AMTA`, `SMJ_KDP`, `SMJ_KDP_U2`, `SMJ_KDP_U3`) | `₹ 3,44,634` | `₹ -9,392` |
| **`Retail & Ecommerce`** | `PT_Retail` | `tblRetailEcom` | `Retail_Amt_Pos`, `Retail_Amt_Neg` | `1` (`SMJ_KDP`) | `₹ 53,106` | `₹ -3,492` |

---

## 5. Interactive Macro Buttons (`Page Up`, `Page Down`, `PDF`) — All Detail Sheets Except `Grand Summary`

> **Note on File Format:** Standard `.xlsx` files cannot store VBA macros. To enable these buttons in Excel, save the workbook as an **Excel Macro-Enabled Workbook (`.xlsm`)** via **File → Save As → Excel Macro-Enabled Workbook (`*.xlsm`)** (e.g., `Output/Party_Advance_Report.xlsm`).

### 5.1 Scope & Placement
- **Included Sheets (4):** `Customer Report`, `Vendor Report`, `Employee Report`, `Retail & Ecommerce`
- **Excluded Sheet (1):** `Grand Summary` *(fits completely on one screen without scrolling or range-selection export)*
- **Button Placement & Freeze Panes:** Place the 3 buttons side-by-side in **Tier 1** (right of the `(+ -)` slicer, inside Rows 1–2) and enable **View → Freeze Panes → Freeze Panes** at cell **`A4`** on each of the 4 detail sheets so the KPI bar, PivotTable headers, and all 3 buttons remain pinned at the top while scrolling.

### 5.2 VBA Module (`modNavigationAndPDF`)

Press **`Alt + F11`** → **Insert → Module** → paste the following VBA code, then draw 3 shapes/buttons on each of the 4 detail sheets labeled **`Page Up`**, **`Page Down`**, and **`PDF`** and assign the matching macro (`Right-click → Assign Macro…`):

```vba
Option Explicit

Public Sub Macro_PageUp()
    ActiveWindow.LargeScroll Up:=1
End Sub

Public Sub Macro_PageDown()
    ActiveWindow.LargeScroll Down:=1
End Sub

Public Sub Macro_ConvertToPDF()
    Dim ws As Worksheet
    Dim defaultRng As Range
    Dim lastRow As Long
    Dim selRng As Range
    Dim savePath As Variant
    Dim defaultFileName As String

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 3 Then lastRow = 3

    If Selection.Cells.Count > 1 Then
        Set defaultRng = Selection
    Else
        Set defaultRng = ws.Range("A1:H" & lastRow)
    End If

    On Error Resume Next
    Set selRng = Application.InputBox( _
        Prompt:="Select the range to convert to PDF (or click OK for the current report range):", _
        Title:="Convert to PDF - Select Range", _
        Default:=defaultRng.Address(External:=False), _
        Type:=8)
    On Error GoTo 0

    If selRng Is Nothing Then Exit Sub

    defaultFileName = ws.Name & "_" & Format(Now, "yyyy-mm-dd_hhmm") & ".pdf"
    If ThisWorkbook.Path <> "" Then
        defaultFileName = ThisWorkbook.Path & "\" & defaultFileName
    End If

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultFileName, _
        FileFilter:="PDF Files (*.pdf), *.pdf", _
        Title:="Save PDF File")

    If VarType(savePath) = vbBoolean Then Exit Sub

    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With

    selRng.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=CStr(savePath), _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=True, _
        OpenAfterPublish:=True
End Sub
```

| Button Caption | Assigned Macro | Behavior |
|---|---|---|
| **`Page Up`** | `Macro_PageUp` | Scrolls up one full viewport page (`LargeScroll Up:=1`). |
| **`Page Down`** | `Macro_PageDown` | Scrolls down one full viewport page (`LargeScroll Down:=1`). |
| **`PDF`** | `Macro_ConvertToPDF` | Opens an interactive **Select Range** prompt (`Type:=8`, pre-filled with the active selection or `A1:H<lastRow>`), then opens the **Save As PDF** dialog to download/export only the chosen range as a 1-page Landscape PDF. |

---

## 6. Refreshing With Updated Input Files

1. Replace `Input/On_Account_Party_Outstanding_Summary_Report.xlsx` with a new export (preserving sheet names `Search Criteria` and `On Account Party Outstanding Su`).
2. Open `Output/Party_Advance_Report.xlsx` in Microsoft Excel and click **Data → Refresh All**.
3. Power Query, the Power Pivot Data Model, all 7 PivotTables, all 28 Slicers, and all `SUBTOTAL` / timestamp formulas update automatically.
