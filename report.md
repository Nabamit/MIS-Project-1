# MIS Project Report: Party Advance & Outstanding Reporting (Zero-Code Excel Guide)

**Target Audience:** Junior MIS Executives and Excel users who know basic Excel (tables, PivotTables, `SUM`) and have **little or no prior experience with Power Query or Power Pivot**.

**Goal of This Report:** Show step by step—using **only mouse clicks, Excel menus, and simple Excel/DAX formulas (no manual M-code writing!)**—how raw ERP data in [On_Account_Party_Outstanding_Summary_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Input/On_Account_Party_Outstanding_Summary_Report.xlsx) is transformed into the 5 interactive MIS sheets inside [Party_Advance_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Output/Party_Advance_Report.xlsx).

---

## 1. End-to-End MIS Workflow Overview

```
Raw ERP Export (Input Folder)
   │
   ├─► Sheet: "Search Criteria" ──────────► Power Query (PQ_SearchCriteria) ──► Timestamp Header on All Reports
   │
   └─► Sheet: "On Account Party Outstanding Su"
          │
          ▼
       Clean & Add Aging Buckets in Power Query (GUI clicks only, Connection Only)
          │
          ├──► Customer Rows   ──► Power Pivot Data Model ──► Customer Report + Slicers + Grand Summary
          ├──► Vendor Rows     ──► Power Pivot Data Model ──► Vendor Report + Slicers + Grand Summary
          ├──► Employee Rows   ──► Power Pivot Data Model ──► Employee Report + Slicers + Grand Summary
          └──► Retail & Ecom   ──► Power Pivot Data Model ──► Retail & Ecommerce Report + Slicers
```

---

## 2. Understanding the Input Data

Open [On_Account_Party_Outstanding_Summary_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Input/On_Account_Party_Outstanding_Summary_Report.xlsx). It contains **3 worksheets**:

1. **`Main`** — Cover page showing company details (`SMJ VENTURE PRIVATE LIMITED`) and explaining that the report calculates party balances on a **FIFO (First-In, First-Out)** voucher-date basis.
2. **`Search Criteria`** — Shows when and how the ERP export was run. Cell `B9` holds the run timestamp (`Wed 16/12/2026 at 12:14:15 PM IST`).
3. **`On Account Party Outstanding Su`** — The main data table containing **254 rows**:
   - **Row 1:** Column Headers (`9` columns)
   - **Rows 2–252:** **251 real party records** (customers, vendors, employees, e-commerce)
   - **Row 253:** Blank row
   - **Row 254:** ERP Grand Total row (`-8,507,726.57` in column `H`, blank in `A:G` and `I`) — *we must exclude this row during loading so our PivotTables never double-count totals.*

### Input Table Description (Why Each Column Exists)

| # | Column Name | Plain-English Meaning & Why Management Needs It |
|---|---|---|
| 1 | **`Accounting site`** | Which factory or branch (`SMJ_AMTA`, `SMJ_KDP`, `SMJ_BRLI`, `SMJ_KDP_U2`, `SMJ_KDP_U3`) owns the ledger balance. |
| 2 | **`Party Category`** | Specific business role (`DISTRIBUTOR`, `MANUFACTURER`, `CREDIT CARD`, `AMTA_SUBCON`, `AMAZON`, etc.)—`27` categories. |
| 3 | **`Party Group`** | **Main business-unit grouping** (`15` groups). This is how we separate Customers, Vendors, Employees, and E-Commerce. |
| 4 | **`Party Type`** | General ERP label (`Employee`, `Supplier/Customer`, `Transporter`). *Not used for splitting Customer vs Vendor because `Supplier/Customer` mixes both.* |
| 5 | **`Party Code`** | Unique ERP code (`P0396`, `E-E0267`, etc.) so two parties with similar names are never merged accidentally. |
| 6 | **`Party Description`** | Full name and city/location of the customer, vendor, or employee (`242` unique names). |
| 7 | **`Account Description`** | Accounting ledger head (`SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, `LOAN STAFF - KDPA`, etc.)—`11` heads. Used as the main rows of **`Grand Summary`**. |
| 8 | **`Outstanding Amount`** | Balance amount in Rupees (`₹`). **Positive (`+`)** means money owed *to* us (or advance we paid); **Negative (`-`)** means money *we* owe (or advance received from a customer). |
| 9 | **`OverDue Days`** | How many days old the voucher balance is as of `16/12/2026`. Used to build aging buckets (`<30`, `30–60`, `60–120`, `120–180`, `>180`, and `<90` vs `>90` days). |

---

## 3. Stage 1: Loading & Generating Queries Using Only Excel Menus (No M-Code Typing!)

Open a brand-new blank Excel workbook and save it as `Output/Party_Advance_Report.xlsx`. Rename `Sheet1` to `Data_Staging`.

### Step 3.1: Load the Timestamp (`PQ_SearchCriteria`)

1. Click **Data** tab → **Get Data** → **From File** → **From Excel Workbook**.
2. Browse to `Input/On_Account_Party_Outstanding_Summary_Report.xlsx` and click **Import**.
3. In the **Navigator** window, click **`Search Criteria`** → click **Transform Data** (bottom right). Power Query Editor opens.
4. Click the filter arrow `▼` on **`Column1`** → uncheck `(null)`, `(blank)`, and `Search Criteria` → click **OK**.
5. Double-click **`Column1`** header → type `Criterion` → press Enter.
6. Double-click **`Column2`** header → type `Value` → press Enter.
7. Hold `Ctrl` and click both **`Criterion`** and **`Value`** headers → right-click → **Remove Other Columns**.
8. Click **Home** → **Close & Load** → **Close & Load To…** → choose **Table** → **Existing worksheet** `=Data_Staging!$A$1` → click **OK**.

---

### Step 3.2: Load & Clean the Main Data (`PQ_Master_Outstanding`)

1. Again click **Data** → **Get Data** → **From File** → **From Excel Workbook** → select `On_Account_Party_Outstanding_Summary_Report.xlsx` → click **`On Account Party Outstanding Su`** → click **Transform Data**.
2. **Promote Headers:** Click **Home** → **Use First Row as Headers**.
3. **Remove the Blank Row (253) and ERP Total Row (254):**
   - Click the filter arrow `▼` on **`Accounting site`** → uncheck `(null)` and `(blank)` → click **OK**.
4. **Fix Column Data Types** (click the small icon on the left side of each column header):
   - Columns `Accounting site` through `Account Description`: make sure they show **`ABC`** (Text).
   - `Outstanding Amount`: choose **Decimal Number** (`1.2`).
   - `OverDue Days`: choose **Whole Number** (`123`).
5. **Rename Columns** (double-click each header so PivotTable columns stay compact):
   - `Accounting site` → `Site`
   - `Party Group` → `Group`
   - `Party Category` → `Category`
   - `Party Code` → `Code`
   - `Party Description` → `Name`
   - `OverDue Days` → `DD`
6. **Create the 3 Slicer Helper Columns Using the Conditional Column Wizard (No Coding!):**

   - **Column A: `Day Range`**
     1. Click **Add Column** tab → **Conditional Column**.
     2. Set **New column name** = `Day Range`.
     3. Fill in the rules row by row using **Add Clause**:
        - If `DD` **is less than or equal to** `30` → Output: `1. <30 Days`
        - Else If `DD` **is less than or equal to** `60` → Output: `2. >30 to <60 Days`
        - Else If `DD` **is less than or equal to** `120` → Output: `3. >60 to <120 Days`
        - Else If `DD` **is less than or equal to** `180` → Output: `4. >120 to <180 Days`
        - **Else:** `5. >180 Days`
     4. Click **OK**. Change its type icon to **`ABC`** (Text).

   - **Column B: `Day Range 90`**
     1. Click **Add Column** → **Conditional Column**.
     2. **New column name** = `Day Range 90`.
     3. If `DD` **is less than or equal to** `90` → Output: `< 90 Days` | **Else:** `> 90 Days` → click **OK**. Change type to **Text**.

   - **Column C: `(+ -)`**
     1. Click **Add Column** → **Conditional Column**.
     2. **New column name** = `(+ -)`.
     3. If `Outstanding Amount` **is greater than or equal to** `0` → Output: `( + )` | **Else:** `( - )` → click **OK**. Change type to **Text**.

7. In the right-hand **Query Settings** pane, change **Name** to `PQ_Master_Outstanding`.
8. Click **Home** → **Close & Load** → **Close & Load To…** → choose **Only Create Connection** → click **OK**.
   - *Why "Only Create Connection"?* We use `PQ_Master_Outstanding` as a clean central pipeline. We will split it into 4 report queries next without reloading raw data 4 times!

---

### Step 3.3: Generate the 4 Report Queries Using "Reference" (No Coding!)

Open **Data** → **Queries & Connections** (a side panel opens on the right).

1. **Create `PQ_Customer`:**
   - Right-click **`PQ_Master_Outstanding`** → click **Reference**.
   - Rename the new query to `PQ_Customer`.
   - Click the filter arrow `▼` on **`Group`** → check ONLY these 6 groups:
     `AGARBATTI_CAMPHOR`, `CMPH_SS`, `CUST_MISC`, `RETAIL - CUSTOMER`, `TOOL ROOM`, `VENT PLUG_B2B` → click **OK**.
   - Click **Home → Close & Load → Close & Load To…** → choose **Table** → Existing worksheet `=Data_Staging!$D$1` → **CHECK the box "Add this data to the Data Model"** → click **OK**. *(Rename the Excel Table to `tblCustomer` via Table Design → Table Name).*

2. **Create `PQ_Employee`:**
   - Right-click **`PQ_Master_Outstanding`** → **Reference** → rename to `PQ_Employee`.
   - Filter **`Group`** → check ONLY `EMPLOYEE`.
   - **Close & Load To…** → Table at `=Data_Staging!$R$1` → **CHECK "Add this data to the Data Model"** → rename table to `tblEmployee`.

3. **Create `PQ_Retail_Ecommerce`:**
   - Right-click **`PQ_Master_Outstanding`** → **Reference** → rename to `PQ_Retail_Ecommerce`.
   - Filter **`Group`** → check ONLY `ECOMMERCE` and `RETAIL - CUSTOMER`.
   - **Close & Load To…** → Table at `=Data_Staging!$AF$1` → **CHECK "Add this data to the Data Model"** → rename table to `tblRetailEcom`.

4. **Create `PQ_Vendor`:**
   - Right-click **`PQ_Master_Outstanding`** → **Reference** → rename to `PQ_Vendor`.
   - Click filter arrow `▼` on **`Group`** → **Text Filters** → **Begins With…** → type `VENDOR` → click **OK** (automatically captures all 7 `VENDOR - *` groups!).
   - **Close & Load To…** → Table at `=Data_Staging!$AT$1` → **CHECK "Add this data to the Data Model"** → rename table to `tblVendor`.

> *(If Excel pops up a Privacy Level message when loading referenced queries, go to **Data → Get Data → Query Options → Current Workbook → Privacy** and select **Ignore the Privacy Levels and potentially improve performance**.)*

### Step 3.4: Add the Customer `Account Description` Slicer List (`tblDimCustAcct`) Without M Code

On `Customer Report`, the `Account Description` slicer should list `SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, and `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`. Since all 82 current customer rows happen to be `SUNDRY DEBTORS`, we create a tiny 3-row lookup table in Excel:

1. On `Data_Staging`, in cell `BI1`, type `Account Description`.
2. In `BI2`: `SUNDRY DEBTORS`
3. In `BI3`: `SUNDRY CREDITORS FOR GOODS`
4. In `BI4`: `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`
5. Click `BI1` → press **`Ctrl + T`** → check **My table has headers** → **OK**.
6. Under **Table Design → Table Name**, rename it to `tblDimCustAcct`.
7. Click **Power Pivot** tab → **Add to Data Model**.

Finally, right-click the `Data_Staging` tab → **Hide** so report users only see the 5 final report sheets.

---

## 4. Stage 2: Connecting & Calculating in Power Pivot (Beginner Guide)

*(If you don't see the **Power Pivot** tab at the top of Excel: go to **File → Options → Add-ins → Manage: COM Add-ins → Go… → check Microsoft Power Pivot for Excel → OK**.)*

### Step 4.1: Connect `tblDimCustAcct` to `tblCustomer`
1. Click **Power Pivot → Manage**.
2. Click **Home → Diagram View**.
3. Drag `Account Description` from **`tblDimCustAcct`** onto `Account Description` in **`tblCustomer`**.
   - This creates a `1` → `*` relationship line so the slicer on `tblDimCustAcct` filters `tblCustomer` cleanly.
4. Switch back to **Data View**.

### Step 4.2: Create Simple Split Measures (Why We Split `+` and `-`)

In the raw data, `Outstanding Amount` has positive (`+`) and negative (`-`) amounts in one column. If we simply sum them, positives and negatives cancel each other out. Instead, click **Power Pivot → Measures → New Measure** and create two simple formulas for each table:

- **For `Customer Report` (Table: `tblCustomer`):**
  - Measure 1 (`Cust_Amt_Pos`): `=CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0)`
  - Measure 2 (`Cust_Amt_Neg`): `=CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0)`
  - *Plain-English translation:* "Add up `Outstanding Amount`, **but only** rows greater than 0 (for `Amount +`) or less than 0 (for `Amount -`)."
- Repeat the exact same pair for **`tblVendor`** (`Vend_Amt_Pos`, `Vend_Amt_Neg`), **`tblEmployee`** (`Emp_Amt_Pos`, `Emp_Amt_Neg`), and **`tblRetailEcom`** (`Retail_Amt_Pos`, `Retail_Amt_Neg`).
- **For `Grand Summary` (90-Day Split on `tblVendor`, `tblCustomer`, `tblEmployee`):**
  Create 4 measures per table adding the `DD <= 90` or `DD > 90` rule:
  - `Pos_LE90`: `=CALCULATE(SUM(tblVendor[Outstanding Amount]), tblVendor[Outstanding Amount] > 0, tblVendor[DD] <= 90)`
  - `Pos_GT90`: `=CALCULATE(SUM(tblVendor[Outstanding Amount]), tblVendor[Outstanding Amount] > 0, tblVendor[DD] > 90)`
  - `Neg_LE90`: `=CALCULATE(SUM(tblVendor[Outstanding Amount]), tblVendor[Outstanding Amount] < 0, tblVendor[DD] <= 90)`
  - `Neg_GT90`: `=CALCULATE(SUM(tblVendor[Outstanding Amount]), tblVendor[Outstanding Amount] < 0, tblVendor[DD] > 90)`

---

## 5. Stage 3: Building Every Output Sheet Step-by-Step (All 5 Sheets in Full Detail)

Create **5 sheets** in this exact order inside [Party_Advance_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Output/Party_Advance_Report.xlsx):
1. `Grand Summary`
2. `Customer Report`
3. `Vendor Report`
4. `Employee Report`
5. `Retail & Ecommerce`

On every sheet, go to **View → uncheck Gridlines** so the sheet looks clean like a printed MIS report.

---

### Sheet 1: `Grand Summary`

#### A. Sheet Header & Section Banners (Rows 1–2)
- **`A1:C1` (Merged):** `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))` — displays `Wed 16/12/2026 at 12:14:15 PM IST` so management knows the exact ERP cutoff time.
- **`G1:I1` (Merged):** `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")` — shows when the Excel report was last refreshed.
- **Row 2 Banners:** Merge `A2:E2` and type `VENDOR` | Merge `G2:K2` and type `CUSTOMER` | Merge `M2:Q2` and type `EMPLOYEE` (leave columns `F` and `L` narrow as spacers).

#### B. Why These 3 PivotTables Are Created (Reason from Main Data)
In the raw data (`On Account Party Outstanding Su`), 251 party rows are spread across `11` accounting heads (`Account Description`). Management does not want to read 251 rows first—they want an executive 1-page comparison of **Vendors**, **Customers**, and **Employees**, grouped by GL account head and split at the **90-day risk line (`<90 D` vs `>90 D`)**.

#### C. Step-by-Step PivotTable Build (Pure GUI)
1. **VENDOR PivotTable (`A3`):** Click `A3` → **Insert → PivotTable → From Data Model** → drag `tblVendor[Account Description]` to **Rows** → drag `Vend_Pos_LE90`, `Vend_Pos_GT90`, `Vend_Neg_LE90`, `Vend_Neg_GT90` to **Values**.
2. **CUSTOMER PivotTable (`G3`):** Click `G3` → **Insert → PivotTable → From Data Model** → drag `tblCustomer[Account Description]` to **Rows** → drag `Cust_Pos_LE90`, `Cust_Pos_GT90`, `Cust_Neg_LE90`, `Cust_Neg_GT90` to **Values**.
3. **EMPLOYEE PivotTable (`M3`):** Click `M3` → **Insert → PivotTable → From Data Model** → drag `tblEmployee[Account Description]` to **Rows** → drag `Emp_Pos_LE90`, `Emp_Pos_GT90`, `Emp_Neg_LE90`, `Emp_Neg_GT90` to **Values**.
4. **Rename the 5 Headers & Style Each Table:**
   - Rename the 4 Value column captions on all 3 tables to: `Amt + (<90 D)`, `Amt + (>90 D)`, `Amt - (<90 D)`, `Amt - (>90 D)`.
   - Set **Design → Report Layout → Show in Tabular Form**, **Subtotals → Do Not Show Subtotals**, **Grand Totals → Off for Rows and Columns**, and **PivotTable Analyze → uncheck `+/- Buttons`**.
   - Shade Row 3 dark charcoal with white bold text; shade `VENDOR` and `CUSTOMER` rows light blue (`#DDEBF7`) with Indian comma formatting; shade `EMPLOYEE` rows light grey (`#EDEDED`).

#### D. Slicers on `Grand Summary`
- `Grand Summary` has **no slicers** (`0` slicers) because it is designed as a fixed, at-a-glance executive balance summary across all sites and categories.

#### E. Output Preview (All 5 Headers & Rows of the 3 PivotTables)

**VENDOR (`A3:E7`):**
| Account Description | Amt + (<90 D) | Amt + (>90 D) | Amt - (<90 D) | Amt - (>90 D) |
|---|---|---|---|---|
| `LOAN MISCELLANEOUS` | | `60,000` | | |
| `RENT (O/S) - BORALI` | | | `-30,000` | |
| `SUNDRY CREDITORS FOR GOODS` | `37,52,894` | `2,000` | `-2,29,76,911` | `-34,065` |
| `SUNDRY CREDITORS FOR SERVICE AND EXPENSES` | `2,43,010` | | `-14,92,080` | |

**CUSTOMER (`G3:K4`):**
| Account Description | Amt + (<90 D) | Amt + (>90 D) | Amt - (<90 D) | Amt - (>90 D) |
|---|---|---|---|---|
| `SUNDRY DEBTORS` | `1,41,89,374` | `10,67,976` | `-35,91,184` | `-33,983` |

**EMPLOYEE (`M3:Q11`, Top 5 Rows):**
| Account Description | Amt + (<90 D) | Amt + (>90 D) | Amt - (<90 D) | Amt - (>90 D) |
|---|---|---|---|---|
| `EMPLOYEES (O/S) - AMTA` | | | `-5` | |
| `EMPLOYEES (O/S) - KDPA` | `10000` | | `-4387` | |
| `LOAN MISCELLANEOUS` | `25000` | `3000` | | |
| `LOAN STAFF - AMTA` | `22000` | `12000` | | |
| `LOAN STAFF - KDPA` | `30000` | `75500` | `-3000` | |

#### F. Description of the 5 PivotTable Headers on `Grand Summary`

| # | Header Name | Why This Column Is Taken |
|---|---|---|
| 1 | **`Account Description`** | Groups balances by the accounting General Ledger head (`SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, `LOAN STAFF - KDPA`, etc.) so finance teams can reconcile directly with Trial Balance heads. |
| 2 | **`Amt + (<90 D)`** | Total positive balance (receivables / advances paid) aged `90` days or less—healthy/current working capital. |
| 3 | **`Amt + (>90 D)`** | Total positive balance aged over `90` days—flags overdue customer collections (`10,67,976`), old vendor advances (`60,000`), and long-pending staff loans. |
| 4 | **`Amt - (<90 D)`** | Total negative balance (bills payable / customer advances received) aged `90` days or less—immediate payment obligations. |
| 5 | **`Amt - (>90 D)`** | Total negative balance aged over `90` days—highlights old unclaimed supplier credits or unadjusted customer advances needing settlement. |

---

### Sheet 2: `Customer Report`

#### A. Sheet Header & Dynamic KPI Bar (Rows 1–2)
- **`A1:C1` (Merged):** `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))` (`Wed 16/12/2026 at 12:14:15 PM IST`).
- **`D1:F1` (Merged):** `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")`.
- **`G1:H1` (Merged):** Static label `Outstanding Amount :` (dark background, white bold text).
- **`G2`:** `=SUBTOTAL(9,G4:G1000)` → displays `₹ 1,52,57,350` (updates live whenever any Slicer is clicked!).
- **`H2`:** `=SUBTOTAL(9,H4:H1000)` → displays `₹ -36,25,167` (updates live whenever any Slicer is clicked!).

#### B. Why This PivotTable Is Created (Reason from Main Data)
In the raw table (`On Account Party Outstanding Su`), customer accounts sit inside **6 specific `Party Group` values** (`AGARBATTI_CAMPHOR`, `CMPH_SS`, `CUST_MISC`, `RETAIL - CUSTOMER`, `TOOL ROOM`, `VENT PLUG_B2B` — `82` rows total, all belonging to `SUNDRY DEBTORS`). Notice we **cannot** filter on `Party Type = Supplier/Customer` because that mixes customers with vendors! Separating these `82` rows into `Customer Report` lets the Sales & Credit Control team track receivables separately from customer advance deposits (`Amount -`).

#### C. Step-by-Step PivotTable Build & Visual Formatting (Pure GUI)
1. Click `A3` → **Insert → PivotTable → From Data Model** → OK.
2. From **`tblCustomer`**, drag these **6 columns** into **Rows** (in exact order):
   `Site` → `Group` → `Category` → `Code` → `Name` → `DD`
3. Drag **`Cust_Amt_Pos`** and **`Cust_Amt_Neg`** into **Values** and rename them to `Amount +` and `Amount -` (Number Format: `General`).
4. Click **Design → Report Layout → Show in Tabular Form**, **Report Layout → Repeat All Item Labels**, **Subtotals → Do Not Show Subtotals**, **Grand Totals → Off for Rows and Columns**, and **PivotTable Analyze → uncheck `+/- Buttons`**.
5. **Conditional Formatting:**
   - Select `A4:H500` (`A4` active) → **New Rule → Formula**: `=LEN($A4)>0` → thin grey border → **Manage Rules → uncheck `Stop If True`**.
   - Select `G4:H500` (`G4` active) → **New Rule → Formula**: `=LEN($A4)>0` → light green fill (`#E2EFDA`) → **uncheck `Stop If True`**.
   - Select `F4:F85` (`DD` column) → **Color Scales → 3-Color Scale** (White → Soft Green → Warm Amber) so extreme overdue accounts (`1364` days, `678` days) stand out immediately.

#### D. The 7 Slicers on `Customer Report` (How to Insert & Why Each One Exists)
Click inside `A4` → **PivotTable Analyze → Insert Slicer**:
- From `tblCustomer`, check **`Site`**, **`(+ -)`**, **`Group`**, **`Category`**, **`Day Range`**, **`Day Range 90`**.
- Click the **`All`** tab in the same dialog → expand **`tblDimCustAcct`** → check **`Account Description`**.
- Set `Site` to **2 columns** and `(+ -)` to **2 columns**, and arrange all 7 slicers to the right of Column `H`.

| Slicer | Items Shown on `Customer Report` | Why This Slicer Is Needed for Customers |
|---|---|---|
| **`Site`** | `SMJ_AMTA`, `SMJ_KDP` | Filter receivables by plant (`Amta` vs `Khadpah/KDP`) for regional sales heads. |
| **`(+ -)`** | `( - )`, `( + )` | One click to view only debtors owing money `( + )` or only advance-paying customers `( - )` like `BAJRANGBALI IMPEX` (`-28,73,569`). |
| **`Group`** | `AGARBATTI_CAMPHOR`, `CMPH_SS`, `CUST_MISC`, `RETAIL - CUSTOMER`, `TOOL ROOM`, `VENT PLUG_B2B` | Isolate specific product divisions (e.g., B2B Vent Plug OEMs vs Agarbatti distributors). |
| **`Category`** | `B2C`, `DISTRIBUTOR`, `EXPORT`, `MANUFACTURER`, `RETAILER`, `SUPER STOCKIST`, `WHOLESALE-RETAIL`, `WHOLESELLER` | Compare channel credit behavior (e.g., `EXPORT` vs `DISTRIBUTOR` vs `MANUFACTURER`). |
| **`Day Range`** | `1. <30` through `5. >180 Days` | Prioritize collection calls by aging bracket (`>180 Days` first). |
| **`Day Range 90`** | `< 90 Days`, `> 90 Days` | Instant 90-day risk filter (`10,67,976` overdue > 90 days). |
| **`Account Description`** | `SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES` | Filter by GL ledger head; includes all 3 customer-relevant ledger heads via `tblDimCustAcct` so future vendor-offset/service entries work automatically. |

#### E. Output Preview (`Customer Report` Headers & Top 5 Rows)
| Site | Group | Category | Code | Name | DD | Amount + | Amount - |
|---|---|---|---|---|---|---|---|
| `SMJ_AMTA` | `AGARBATTI_CAMPHOR` | `DISTRIBUTOR` | `P0177` | `SANJAY KUMAR PANDEY,Rishra` | `47` | | `-1049` |
| `SMJ_AMTA` | `AGARBATTI_CAMPHOR` | `DISTRIBUTOR` | `P0243` | `B.S.ENTERPRISE, Batanagar` | `27` | `18533` | |
| `SMJ_AMTA` | `AGARBATTI_CAMPHOR` | `DISTRIBUTOR` | `P0251` | `BENOY TRADERS, Garia` | `47` | | `-10627` |
| `SMJ_AMTA` | `AGARBATTI_CAMPHOR` | `DISTRIBUTOR` | `P0252` | `BHAGWANDAS ASHOKKUMAR, Raigarh` | `5` | `29504` | |
| `SMJ_AMTA` | `AGARBATTI_CAMPHOR` | `DISTRIBUTOR` | `P0292` | `LAKSHMI SUGANDHALAY, Zanbazar` | `13` | `25586` | |

#### F. Complete Column Description of `Customer Report` PivotTable

| Col | Output Column | Why This Column Is Taken for `Customer Report` |
|---|---|---|
| `A` | **`Site`** | Identifies which branch/unit invoiced the customer (`SMJ_AMTA` or `SMJ_KDP`). |
| `B` | **`Group`** | Shows the customer's business division (`VENT PLUG_B2B`, `AGARBATTI_CAMPHOR`, `TOOL ROOM`, etc.). |
| `C` | **`Category`** | Identifies the customer's trade channel (`MANUFACTURER`, `DISTRIBUTOR`, `EXPORT`, `B2C`, etc.). |
| `D` | **`Code`** | Unique ERP customer code (`P0177`, `P0243`, etc.) to prevent confusion between similarly named buyers. |
| `E` | **`Name`** | Customer's full name and city so collectors know exactly whom to contact. |
| `F` | **`DD`** | Overdue days since voucher date; color-coded so high-age balances (`608`, `1364`) stand out immediately. |
| `G` | **`Amount +`** | Receivable balance owed by the customer (`₹ 1,52,57,350` total). |
| `H` | **`Amount -`** | Advance/credit balance lying in the customer's account (`₹ -36,25,167` total). |

---

### Sheet 3: `Vendor Report`

#### A. Sheet Header & Dynamic KPI Bar (Rows 1–2)
- **`A1:C1` (Merged):** `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))`
- **`D1:F1` (Merged):** `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")`
- **`G1:H1` (Merged):** `Outstanding Amount :`
- **`G2`:** `=SUBTOTAL(9,G4:G1000)` → displays `₹ 40,57,904` (advances paid to vendors).
- **`H2`:** `=SUBTOTAL(9,H4:H1000)` → displays `₹ -2,45,33,056` (total payables owed to vendors).

#### B. Why This PivotTable Is Created (Reason from Main Data)
In the raw data, **118 rows** belong to `Party Group` values starting with `VENDOR` (`VENDOR - AGBT`, `VENDOR - CAMPHOR`, `VENDOR - MISC`, `VENDOR - SOFTWARE_IT`, `VENDOR - TOOLROOM`, `VENDOR - TRANSPORT_FORWADER`, `VENDOR - VP`). Procurement and Accounts Payable need a dedicated sheet to monitor **unpaid supplier bills (`Amount -`)** separately from **advances already paid to suppliers/machinery makers (`Amount +`)** (like `J. K. MACHINES` `28,06,750` or `MILACRON INDIA` `6,00,000`).

#### C. Step-by-Step PivotTable Build & Visual Formatting (Pure GUI)
1. Click `A3` → **Insert → PivotTable → From Data Model** → OK.
2. From **`tblVendor`**, drag into **Rows**: `Site` → `Group` → `Category` → `Code` → `Name` → `DD`.
3. Drag **`Vend_Amt_Pos`** and **`Vend_Amt_Neg`** into **Values** and rename to `Amount +` and `Amount -` (`General` format).
4. Set **Tabular Form**, **Repeat All Item Labels**, **Subtotals Off**, **Grand Totals Off**, **`+/- Buttons` Off**.
5. Apply the same 3 Conditional Formatting rules (`=LEN($A4)>0` borders on `A4:H500`, `=LEN($A4)>0` green fill on `G4:H500` with `Stop If True` unchecked, and 3-Color Scale on `DD` cells `F4:F121`).

#### D. The 7 Slicers on `Vendor Report` (How to Insert & Why Each One Exists)
Click inside `A4` → **PivotTable Analyze → Insert Slicer** → check all 7 fields from **`tblVendor`**: `Site`, `(+ -)`, `Group`, `Category`, `Day Range`, `Day Range 90`, `Account Description`. Set `Site` to **3 columns** and `(+ -)` to **2 columns**.

| Slicer | Items Shown on `Vendor Report` | Why This Slicer Is Needed for Vendors |
|---|---|---|
| **`Site`** | `SMJ_AMTA`, `SMJ_BRLI`, `SMJ_KDP` | Review supplier payables by unit (including Borali `SMJ_BRLI` rent/electricity). |
| **`(+ -)`** | `( - )`, `( + )` | Instantly isolate **vendor advances `( + )`** (`₹ 40,57,904`) waiting for bills/materials vs **pending vendor payables `( - )`** (`₹ -2,45,33,056`). |
| **`Group`** | All 7 `VENDOR - *` groups | Filter by procurement department (Camphor, Agarbatti, Vent Plug, Toolroom, IT, Logistics). |
| **`Category`** | `15` categories (`CREDIT CARD`, `IMPORT`, `TRANSPORTER`, `PRINTER`, `LAND LORD`, `POWER_FUEL`, etc.) | Crucial for Accounts Payable—lets you isolate `CREDIT CARD` dues, `TRANSPORTER` freight bills, or `IMPORT` vendors (`SPC TECHNOLOGIES`) in one click. |
| **`Day Range`** | `1. <30` through `5. >180 Days` | Track vendor payment cycle age and spot overdue advances > 180 days (`MD MOKBUL ISLAM AKUNJI` at `187` days). |
| **`Day Range 90`** | `< 90 Days`, `> 90 Days` | Check old vendor disputes or unadjusted advances older than 90 days (`62,000` positive, `-34,065` negative). |
| **`Account Description`** | `LOAN MISCELLANEOUS`, `RENT (O/S) - BORALI`, `SUNDRY CREDITORS FOR GOODS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES` | Separate raw-material suppliers (`FOR GOODS`) from service/utility/rent bills (`FOR SERVICE AND EXPENSES` / `RENT (O/S)`). |

#### E. Output Preview (`Vendor Report` Headers & Top 5 Rows)
| Site | Group | Category | Code | Name | DD | Amount + | Amount - |
|---|---|---|---|---|---|---|---|
| `SMJ_AMTA` | `VENDOR - AGBT` | `AMTA_SUBCON` | `P0587` | `DIPA NAYEK, Howrah` | `15` | | `-10960` |
| `SMJ_AMTA` | `VENDOR - AGBT` | `AMTA_SUBCON` | `P0697` | `MANGALA RUIDAS, Howrah` | `15` | | `-16447` |
| `SMJ_AMTA` | `VENDOR - AGBT` | `AMTA_SUBCON` | `P0825` | `SIMA BAG, Howrah` | `14` | | `-10290` |
| `SMJ_AMTA` | `VENDOR - AGBT` | `AMTA_SUBCON` | `P0852` | `TAGARI NATH, Howrah` | `15` | | `-7178` |
| `SMJ_AMTA` | `VENDOR - AGBT` | `AMTA_SUBCON` | `P1661` | `PRATIMA KAUR,Howrah` | `13` | | `-8498` |

#### F. Complete Column Description of `Vendor Report` PivotTable

| Col | Output Column | Why This Column Is Taken for `Vendor Report` |
|---|---|---|
| `A` | **`Site`** | Shows which plant (`SMJ_AMTA`, `SMJ_BRLI`, `SMJ_KDP`) booked the vendor invoice or advance. |
| `B` | **`Group`** | Identifies the purchasing vertical (`VENDOR - CAMPHOR`, `VENDOR - VP`, `VENDOR - TOOLROOM`, etc.). |
| `C` | **`Category`** | Distinguishes vendor type (`MANUFACTURER`, `TRANSPORTER`, `CREDIT CARD`, `SERVICE PROVIDER`, `SUBCON`, etc.). |
| `D` | **`Code`** | Unique ERP vendor ID (`P0587`, `P1140`, etc.)—note `P1140` appears twice because it has both Goods and Service balances. |
| `E` | **`Name`** | Vendor/bank/card name and city for payment batch preparation. |
| `F` | **`DD`** | Days elapsed since voucher date so AP prioritizes oldest payables and tracks old vendor advances. |
| `G` | **`Amount +`** | Debit balance / advance paid to vendors (`₹ 40,57,904` total) where goods/bills are yet to be adjusted. |
| `H` | **`Amount -`** | Credit balance / net payable owed to vendors (`₹ -2,45,33,056` total). |

---

### Sheet 4: `Employee Report`

#### A. Sheet Header & Dynamic KPI Bar (Rows 1–2)
- **`A1:C1` (Merged):** `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))`
- **`D1:F1` (Merged):** `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")`
- **`G1:H1` (Merged):** `Outstanding Amount :`
- **`G2`:** `=SUBTOTAL(9,G4:G1000)` → displays `₹ 3,44,634` (loans/advances recoverable from employees).
- **`H2`:** `=SUBTOTAL(9,H4:H1000)` → displays `₹ -9,392` (reimbursements/salary payables owed to employees).

#### B. Why This PivotTable Is Created (Reason from Main Data)
In the raw data, **49 rows** have `Party Group = EMPLOYEE`. Notice a crucial detail: **45 rows** say `Party Type = Employee`, while **4 rows** (`E-E0069`..`E-E0591` subcontractor/SC employees) say `Party Type = Supplier/Customer`! Filtering on `Party Group = EMPLOYEE` captures all **49 employee rows** accurately so HR & Payroll can track staff loans, worker loans, and expense reimbursements separately from commercial vendors/customers.

#### C. Step-by-Step PivotTable Build & Visual Formatting (Pure GUI)
1. Click `A3` → **Insert → PivotTable → From Data Model** → OK.
2. From **`tblEmployee`**, drag into **Rows**: `Site` → `Group` → `Category` → `Code` → `Name` → `DD`.
3. Drag **`Emp_Amt_Pos`** and **`Emp_Amt_Neg`** into **Values** and rename to `Amount +` and `Amount -` (`General` format).
4. Set **Tabular Form**, **Repeat All Item Labels**, **Subtotals Off**, **Grand Totals Off**, **`+/- Buttons` Off**.
5. Apply the same 3 Conditional Formatting rules (`=LEN($A4)>0` borders on `A4:H500`, `=LEN($A4)>0` green fill on `G4:H500` with `Stop If True` unchecked, and 3-Color Scale on `DD` cells `F4:F52`).

#### D. The 7 Slicers on `Employee Report` (How to Insert & Why Each One Exists)
Click inside `A4` → **PivotTable Analyze → Insert Slicer** → check all 7 fields from **`tblEmployee`**: `Site`, `(+ -)`, `Group`, `Category`, `Day Range`, `Day Range 90`, `Account Description`. Set `Site` to **2 columns** and `(+ -)` to **2 columns**.

| Slicer | Items Shown on `Employee Report` | Why This Slicer Is Needed for Employees |
|---|---|---|
| **`Site`** | `SMJ_AMTA`, `SMJ_KDP`, `SMJ_KDP_U2`, `SMJ_KDP_U3` | Allows plant HR heads (`Amta`, `KDP`, `Unit 2`, `Unit 3`) to review only their own staff/worker loans. |
| **`(+ -)`** | `( - )`, `( + )` | Separate **recoverables from staff `( + )`** vs **payables to staff `( - )`**. |
| **`Group`** | `EMPLOYEE` | Confirms the sheet is scoped strictly to Employee records. |
| **`Category`** | `AMTA_EMPLOYEE`, `AMTA_SC_EMPLOYEE`, `KDP_SC_EMPLOYEE`, `KDP_U2_EMPLOYEE`, `KDP_U3_EMPLOYEE` | Separates regular payroll staff (`*_EMPLOYEE`) from subcontracted/site staff (`*_SC_EMPLOYEE`). |
| **`Day Range`** | `1. <30` through `5. >180 Days` | Identifies long-unrecovered employee loans (`207` to `554` days old). |
| **`Day Range 90`** | `< 90 Days`, `> 90 Days` | Quickly isolates old loans `> 90 Days` needing payroll deduction follow-up. |
| **`Account Description`** | `8` heads (`EMPLOYEES (O/S) - AMTA/KDPA`, `LOAN STAFF`, `LOAN WORKERS`, `LOAN MISCELLANEOUS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`) | Essential for HR—distinguishes **Staff Loans** vs **Worker Loans** vs **Monthly Expense Reimbursements (`SUNDRY CREDITORS FOR SERVICE AND EXPENSES`)**. |

#### E. Output Preview (`Employee Report` Headers & Top 5 Rows)
| Site | Group | Category | Code | Name | DD | Amount + | Amount - |
|---|---|---|---|---|---|---|---|
| `SMJ_AMTA` | `EMPLOYEE` | `AMTA_EMPLOYEE` | `E-E0075` | `BALIKA PATRA` | `16` | | `-1` |
| `SMJ_AMTA` | `EMPLOYEE` | `AMTA_EMPLOYEE` | `E-E0083` | `MALOTI GHANTI` | `16` | | `-1` |
| `SMJ_AMTA` | `EMPLOYEE` | `AMTA_EMPLOYEE` | `E-E0086` | `PRATIMA BAR` | `16` | | `-1` |
| `SMJ_AMTA` | `EMPLOYEE` | `AMTA_EMPLOYEE` | `E-E0159` | `SOMNATH DAS` | `16` | | `-1` |
| `SMJ_AMTA` | `EMPLOYEE` | `AMTA_EMPLOYEE` | `E-E0192` | `CHOTU SANTRA` | `16` | | `-1` |

#### F. Complete Column Description of `Employee Report` PivotTable

| Col | Output Column | Why This Column Is Taken for `Employee Report` |
|---|---|---|
| `A` | **`Site`** | Identifies the factory/unit (`SMJ_AMTA`, `SMJ_KDP`, `SMJ_KDP_U2`, `SMJ_KDP_U3`) where the employee works. |
| `B` | **`Group`** | Fixed as `EMPLOYEE` to confirm dataset scope. |
| `C` | **`Category`** | Distinguishes payroll employees vs contract/SC employees by plant. |
| `D` | **`Code`** | Employee ID (`E-E0075`, `E-E0234`, etc.) used by Payroll for salary deductions. |
| `E` | **`Name`** | Employee's full name (with SC plant tag where applicable). |
| `F` | **`DD`** | Age of the loan/advance in days (`1` to `554` days) so HR flags overdue advances. |
| `G` | **`Amount +`** | Loan or advance recoverable from the employee (`₹ 3,44,634` total). |
| `H` | **`Amount -`** | Salary/expense payable owed to the employee (`₹ -9,392` total). |

---

### Sheet 5: `Retail & Ecommerce`

#### A. Sheet Header & Dynamic KPI Bar (Rows 1–2)
- **`A1:C1` (Merged):** `=INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))`
- **`D1:F1` (Merged):** `="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")`
- **`G1:H1` (Merged):** `Outstanding Amount :`
- **`G2`:** `=SUBTOTAL(9,G4:G1000)` → displays `₹ 53,106` (retail receivables + Amazon wallet debit).
- **`H2`:** `=SUBTOTAL(9,H4:H1000)` → displays `₹ -3,492` (Amazon wallet credit entry).

#### B. Why This PivotTable Is Created (Reason from Main Data)
In the raw data, **2 rows** belong to `ECOMMERCE` (`P3399 Amazon pay Wallet` with `+3,492` and `-3,492`) and **8 rows** belong to `RETAIL - CUSTOMER` (`B2C` and `WHOLESALE-RETAIL` counter/employee sales at `SMJ_KDP`). Retail & E-Commerce operations need a clean **10-row** tracker to reconcile Amazon wallet settlements alongside walk-in/B2C retail receivables without wading through industrial B2B or vendor ledgers.

#### C. Step-by-Step PivotTable Build & Visual Formatting (Pure GUI)
1. Click `A3` → **Insert → PivotTable → From Data Model** → OK.
2. From **`tblRetailEcom`**, drag into **Rows**: `Site` → `Group` → `Category` → `Code` → `Name` → `DD`.
3. Drag **`Retail_Amt_Pos`** and **`Retail_Amt_Neg`** into **Values** and rename to `Amount +` and `Amount -` (`General` format).
4. Set **Tabular Form**, **Repeat All Item Labels**, **Subtotals Off**, **Grand Totals Off**, **`+/- Buttons` Off**.
5. Apply the same 3 Conditional Formatting rules (`=LEN($A4)>0` borders on `A4:H500`, `=LEN($A4)>0` green fill on `G4:H500` with `Stop If True` unchecked, and 3-Color Scale on `DD` cells `F4:F13`).

#### D. The 7 Slicers on `Retail & Ecommerce` (How to Insert & Why Each One Exists)
Click inside `A4` → **PivotTable Analyze → Insert Slicer** → check all 7 fields from **`tblRetailEcom`**: `Site`, `(+ -)`, `Group`, `Category`, `Day Range`, `Day Range 90`, `Account Description`. Set `Site` to **1 column** and `(+ -)` to **2 columns**.

| Slicer | Items Shown on `Retail & Ecommerce` | Why This Slicer Is Needed for Retail & E-Commerce |
|---|---|---|
| **`Site`** | `SMJ_KDP` | Confirms all retail & e-commerce balances currently originate from `SMJ_KDP`. |
| **`(+ -)`** | `( - )`, `( + )` | Quickly isolate offsetting wallet credit `( - )` vs retail/wallet receivables `( + )`. |
| **`Group`** | `ECOMMERCE`, `RETAIL - CUSTOMER` | Toggle between **Amazon E-Commerce** vs **Offline Retail Customers**. |
| **`Category`** | `AMAZON`, `B2C`, `WHOLESALE-RETAIL` | Compare Marketplace (`AMAZON`), direct counter (`B2C`), and local shop (`WHOLESALE-RETAIL`) balances. |
| **`Day Range`** | `1. <30 Days`, `4. >120 to <180 Days`, `5. >180 Days` | Instantly highlights that all offline retail dues are fresh (`<30 Days`), while the only old items (`165` & `213` days) are the two `Amazon pay Wallet` entries! |
| **`Day Range 90`** | `< 90 Days`, `> 90 Days` | One click separates current retail receivables (`< 90 Days`) from old Amazon wallet reconciliation items (`> 90 Days`). |
| **`Account Description`** | `SUNDRY CREDITORS FOR GOODS`, `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`, `SUNDRY DEBTORS` | Reveals that the `Amazon pay Wallet` entries sit under `SUNDRY CREDITORS` (`+3492` & `-3492`) while retail sales sit under `SUNDRY DEBTORS`! |

#### E. Output Preview (`Retail & Ecommerce` Headers & Top 5 Rows)
| Site | Group | Category | Code | Name | DD | Amount + | Amount - |
|---|---|---|---|---|---|---|---|
| `SMJ_KDP` | `ECOMMERCE` | `AMAZON` | `P3399` | `Amazon pay Wallet` | `165` | | `-3492` |
| `SMJ_KDP` | `ECOMMERCE` | `AMAZON` | `P3399` | `Amazon pay Wallet` | `213` | `3492` | |
| `SMJ_KDP` | `RETAIL - CUSTOMER` | `B2C` | `P2066` | `RETAIL SALES (EMPLOYEE)` | `4` | `1595` | |
| `SMJ_KDP` | `RETAIL - CUSTOMER` | `B2C` | `P2388` | `ANKIT JAISWAL,Bowbazar Shop` | `8` | `2100` | |
| `SMJ_KDP` | `RETAIL - CUSTOMER` | `B2C` | `P3938` | `RETAIL SALES OTHERS 202610` | `4` | `4225` | |

#### F. Complete Column Description of `Retail & Ecommerce` PivotTable

| Col | Output Column | Why This Column Is Taken for `Retail & Ecommerce` |
|---|---|---|
| `A` | **`Site`** | Identifies the operating branch (`SMJ_KDP`) managing retail/e-commerce billing. |
| `B` | **`Group`** | Separates online marketplace (`ECOMMERCE`) from physical retail (`RETAIL - CUSTOMER`). |
| `C` | **`Category`** | Distinguishes channel (`AMAZON`, `B2C`, `WHOLESALE-RETAIL`). |
| `D` | **`Code`** | Party/wallet code (`P3399` for Amazon, `P2066`–`P3995` for retail buyers). |
| `E` | **`Name`** | Exact wallet or retail customer name and locality (`Ultadanga`, `Kankurgachi`, `Bowbazar`, `Howrah`). |
| `F` | **`DD`** | Aging days—immediately shows the `+3492` / `-3492` Amazon wallet rows are `165` and `213` days old and ready to be knocked off against each other! |
| `G` | **`Amount +`** | Retail receivables and wallet debit balance (`₹ 53,106` total). |
| `H` | **`Amount -`** | Wallet credit balance (`₹ -3,492` total). |

---

## 6. Stage 4: Adding Interactive Macro Buttons (`Page Up`, `Page Down`, `PDF`)

All **4 detail sheets** (**`Customer Report`**, **`Vendor Report`**, **`Employee Report`**, **`Retail & Ecommerce`**) include **3 macro buttons** at the top right for easy scrolling and one-click PDF export. **`Grand Summary` does NOT get these buttons** because it fits completely on a single screen.

> **Important Prerequisite:** Excel does not allow macros inside `.xlsx` files. Before adding buttons, click **File → Save As** and save your workbook as **Excel Macro-Enabled Workbook (`*.xlsm`)** (e.g., `Output/Party_Advance_Report.xlsm`).

### Step 6.1: Turn On the Developer Tab & Add the 3 Macros
1. If you don't see the **Developer** tab on Excel's top ribbon: go to **File → Options → Customize Ribbon** → check **`Developer`** on the right list → click **OK**.
2. Click **Developer → Visual Basic** (a new window opens).
3. In the top menu of that window, click **Insert → Module**.
4. Copy and paste these 3 ready-made macros into the blank module window, then close the Visual Basic window:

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

### Step 6.2: Draw & Connect the 3 Buttons on Each of the 4 Detail Sheets
Repeat these steps on **`Customer Report`**, **`Vendor Report`**, **`Employee Report`**, and **`Retail & Ecommerce`** *(do NOT add them to `Grand Summary`)*:

1. Click **Insert → Illustrations → Shapes → Rectangle: Rounded Corners** and draw **3 buttons** side-by-side in **Rows 1–2** right next to the `(+ -)` slicer.
2. Double-click each button and type its exact label:
   - Button 1: **`Page Up`**
   - Button 2: **`Page Down`**
   - Button 3: **`PDF`**
3. Right-click each button → **Assign Macro…**:
   - Assign **`Macro_PageUp`** to **`Page Up`**.
   - Assign **`Macro_PageDown`** to **`Page Down`**.
   - Assign **`Macro_ConvertToPDF`** to **`PDF`**.
4. Click cell **`A4`** → click **View → Freeze Panes → Freeze Panes** so Rows 1–3 (headers, `Outstanding Amount`, and the 3 buttons) stay pinned at the top while scrolling.

### Step 6.3: How Each Button Works for the End User

| Button Name | What Happens When Clicked |
|---|---|
| **`Page Up`** | Scrolls the sheet up by one page (`ActiveWindow.LargeScroll Up:=1`). |
| **`Page Down`** | Scrolls the sheet down by one page (`ActiveWindow.LargeScroll Down:=1`). |
| **`PDF`** | 1. Opens a **"Select Range"** popup (auto-filled with the active report table `A1:H...`, or drag your mouse over any custom range you want).<br>2. Click **OK**, then choose where to save/download the `.pdf` file in the **Save As** dialog.<br>3. Exports the selected range cleanly as a 1-page Landscape PDF and opens it automatically. |

---

## 7. Refreshing Next Month (One-Click Update)

Whenever you receive a new `On_Account_Party_Outstanding_Summary_Report.xlsx` file:
1. Replace the file in the `Input/` folder (keeping the same file name and sheet names).
2. Open `Output/Party_Advance_Report.xlsx` and click **Data → Refresh All**.
3. Every Power Query table, Data Model measure, PivotTable, KPI header (`G2:H2`), timestamp (`A1`), and Slicer updates automatically!
