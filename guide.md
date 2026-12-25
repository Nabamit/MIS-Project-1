# Student MIS Walkthrough Guide: Building the Party Advance Report in Excel (Power Query & Power Pivot)

Welcome! This guide is written for students who already know the basics of **Power Query** (loading a table, filtering rows) and **Power Pivot** (opening the Data Model, writing a basic `SUM` measure), and want to learn how to build a **complete, executive-ready MIS dashboard** from scratch inside **Microsoft Excel**.

We will cover **every sheet, every cell, every formula, every PivotTable setting, and every Slicer** in [Party_Advance_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Output/Party_Advance_Report.xlsx)—explaining **what** to click or type, **how** to do it step by step, and **why** each step matters in real-world finance MIS reporting.

---

## Part 1: Understanding the Business Problem & Raw Input Data

Open [On_Account_Party_Outstanding_Summary_Report.xlsx](file:///c:/Users/ASUS/Desktop/MIS%20Project/Test%20PQ/Party%20Advance/Input/On_Account_Party_Outstanding_Summary_Report.xlsx). Notice it has **3 sheets**:

1. **`Main`** — Cover page showing the company name (`SMJ VENTURE PRIVATE LIMITED`) and explaining that balances are calculated on a **FIFO (First-In, First-Out)** voucher-date basis.
2. **`Search Criteria`** — Metadata about when and how the ERP report was generated. Cell `B9` holds the exact timestamp (`Wed 16/12/2026 at 12:14:15 PM IST`).
   - **Why we care:** Management always asks *"As of when is this number?"* Instead of typing the date manually every week, we will pull `Search Criteria` with Power Query and display `B9` dynamically on every report sheet.
3. **`On Account Party Outstanding Su`** — The actual raw data (`254` rows total):
   - **Row 1:** Column headers (`Accounting site`, `Party Category`, `Party Group`, `Party Type`, `Party Code`, `Party Description`, `Account Description`, `Outstanding Amount`, `OverDue Days`).
   - **Rows 2–252:** `251` real party/employee balances.
   - **Row 253:** Completely blank row.
   - **Row 254:** ERP Grand Total row (`-8,507,726.57` in `Outstanding Amount`, blank in all other columns).

### Why Can't We Just Send This Raw Sheet to Management?

1. **Mixed Stakeholders:** Customers (who owe us money), Vendors (whom we owe or paid advances to), Employees (staff/worker loans), and E-Commerce wallets (`Amazon pay Wallet`) are all mixed into one table.
2. **One Mixed Amount Column (`Outstanding Amount`):** Positive numbers (`+`) and negative numbers (`-`) sit in the same column. In accounting MIS, you **never** net a customer receivable against another customer's advance deposit—`+1,00,000` owed by Customer A and `-1,00,000` advance from Customer B is NOT `0`! They must be shown in two separate columns: **`Amount +`** and **`Amount -`**.
3. **Trap in `Party Type`:** A beginner might look at `Party Type` (`Employee`, `Supplier/Customer`, `Transporter`) and try to filter on it. **Don't!** Both Customers AND almost all Vendors say `Supplier/Customer` (`202` rows). Instead, **`Party Group`** (`15` unique values) is the true business classification column:
   - **Customer groups (6):** `AGARBATTI_CAMPHOR`, `CMPH_SS`, `CUST_MISC`, `RETAIL - CUSTOMER`, `TOOL ROOM`, `VENT PLUG_B2B`
   - **Employee group (1):** `EMPLOYEE`
   - **Retail & E-Commerce groups (2):** `ECOMMERCE`, `RETAIL - CUSTOMER` *(Notice `RETAIL - CUSTOMER` belongs to both Customer Report and Retail & Ecommerce!)*
   - **Vendor groups (7):** All groups starting with `VENDOR` (`VENDOR - AGBT`, `VENDOR - CAMPHOR`, `VENDOR - MISC`, `VENDOR - SOFTWARE_IT`, `VENDOR - TOOLROOM`, `VENDOR - TRANSPORT_FORWADER`, `VENDOR - VP`)
4. **Trap at Row 254:** If you forget to remove Row 254 (`-8,507,726.57`), every PivotTable total will be wrong!

---

## Part 2: Extracting & Cleaning Data in Power Query

### Step 2.1: Create `PQ_SearchCriteria` (To Automate the Timestamp)

1. Open a new blank Excel workbook → go to **Data → Get Data → From File → From Excel Workbook**.
2. Pick `Input/On_Account_Party_Outstanding_Summary_Report.xlsx` → select **`Search Criteria`** → click **Transform Data**.
3. In the Power Query Editor:
   - Click the filter arrow on **`Column1`** → uncheck `(null)`, blank, and `"Search Criteria"` (keeps only the 7 parameter rows like `As On Date`, `Time Stamp`).
   - Double-click **`Column1`** header → rename to `Criterion`. Double-click **`Column2`** → rename to `Value`.
   - Select both columns → right-click → **Remove Other Columns**.
   - Make sure both are **Text** (`ABC` icon).
4. Rename the query in the right-hand **Query Settings** pane to `PQ_SearchCriteria`.
5. Click **Home → Close & Load → Close & Load To…** → choose **Table** → **Existing worksheet** `Data_Staging!$A$1` (first rename `Sheet1` to `Data_Staging`). Do **not** check "Add this data to the Data Model" (we only need it for an Excel lookup formula).

### Step 2.2: Create `PQ_Master_Outstanding` (Single Source of Truth)

1. Again go to **Data → Get Data → From File → From Excel Workbook** → select **`On Account Party Outstanding Su`** → **Transform Data**.
2. **Promote Headers:** Click **Home → Use First Row as Headers**.
3. **Remove Blank & Total Rows:** Click the filter arrow on `Accounting site` → uncheck `(null)` and `(blank)`.
   - *Why `Accounting site`?* Every valid record has a site (`SMJ_AMTA`, `SMJ_KDP`, etc.), whereas Row 253 (blank) and Row 254 (Grand Total) have `null`/empty in `Accounting site`. Filtering here cleanly leaves all `251` records.
4. **Set Data Types:**
   - `Accounting site`, `Party Category`, `Party Group`, `Party Type`, `Party Code`, `Party Description`, `Account Description` → **Text**
   - `Outstanding Amount` → **Decimal Number** (`1.2`)
   - `OverDue Days` → **Whole Number** (`123`)
5. **Rename Columns for Compact MIS Headers:**
   - *Why rename?* In the final PDFs, the PivotTable columns have short, punchy headers so all 8 table columns + 7 slicers fit on **one landscape page** without horizontal scrolling.
   - Rename:
     - `Accounting site` → `Site`
     - `Party Group` → `Group`
     - `Party Category` → `Category`
     - `Party Code` → `Code`
     - `Party Description` → `Name`
     - `OverDue Days` → `DD` *(short for Due Days)*
6. **Add 3 Helper Columns for Slicers (**Add Column → Conditional Column**):**

   - **Helper Column 1: `Day Range`** *(5-bucket aging filter)*
     - **Why the `"1. "`, `"2. "` number prefixes?** If you named them `"<30 Days"`, `">30 to <60 Days"`, `">180 Days"`, Excel Slicers sort alphabetically and put `120` before `30` and `<` in the wrong place! Adding `"1. "`, `"2. "`, `"3. "`, `"4. "`, `"5. "` forces the Slicer buttons to always appear in chronological aging order.
     - Formula (**Add Column → Custom Column**):
       ```powerquery
       if [DD] <= 30 then "1. <30 Days"
       else if [DD] <= 60 then "2. >30 to <60 Days"
       else if [DD] <= 120 then "3. >60 to <120 Days"
       else if [DD] <= 180 then "4. >120 to <180 Days"
       else "5. >180 Days"
       ```

   - **Helper Column 2: `Day Range 90`** *(2-bucket management risk filter)*
     - **Why add a 90-day flag?** Management often wants one click to isolate **high-risk overdue accounts (`> 90 Days`)** vs current accounts (`< 90 Days`).
     - Formula:
       ```powerquery
       if [DD] <= 90 then "< 90 Days" else "> 90 Days"
       ```

   - **Helper Column 3: `(+ -)`** *(Sign toggle for Slicers)*
     - **Why add `(+ -)`?** Even though `Amount +` and `Amount -` are separate columns, a user reviewing `Vendor Report` might want to click **`( + )`** in the `(+ -)` slicer to see *only vendors who owe us money (debit balances / advances paid)*, hiding all normal payable rows!
     - Formula:
       ```powerquery
       if [Outstanding Amount] >= 0 then "( + )" else "( - )"
       ```
     - Set all 3 new columns' data type to **Text**.

7. Rename the query to `PQ_Master_Outstanding`.
8. Click **Home → Close & Load → Close & Load To…** → choose **Only Create Connection** (leave "Add this data to the Data Model" **unchecked**).

### Step 2.3: Create the 4 Report Queries Using **Reference** (Not Duplicate!)

Open **Data → Queries & Connections**, right-click `PQ_Master_Outstanding`, and choose **Reference** *(never Duplicate, because Reference reuses `PQ_Master_Outstanding`'s cleaning steps—if you ever add a new cleaning rule later, all 4 child queries inherit it automatically!)*.

Create these 4 referenced queries:

1. **`PQ_Customer`**: Filter `Group` where `Group` is in `{"AGARBATTI_CAMPHOR", "CMPH_SS", "CUST_MISC", "RETAIL - CUSTOMER", "TOOL ROOM", "VENT PLUG_B2B"}` (`82` rows).
   - Load to `Data_Staging!$D$1` as Table (`tblCustomer`) **AND check "Add this data to the Data Model"**.
2. **`PQ_Employee`**: Filter `Group` = `"EMPLOYEE"` (`49` rows).
   - Load to `Data_Staging!$R$1` as Table (`tblEmployee`) **AND check "Add this data to the Data Model"**.
3. **`PQ_Retail_Ecommerce`**: Filter `Group` where `Group` is in `{"ECOMMERCE", "RETAIL - CUSTOMER"}` (`10` rows).
   - Load to `Data_Staging!$AF$1` as Table (`tblRetailEcom`) **AND check "Add this data to the Data Model"**.
4. **`PQ_Vendor`**: Filter `Group` → **Text Filters → Begins With** `"VENDOR"` (`118` rows).
   - Load to `Data_Staging!$AT$1` as Table (`tblVendor`) **AND check "Add this data to the Data Model"**.

> **Why 4 separate Data Model tables instead of 1 big table?**
> 1. **Clean Slicers:** On `Customer Report`, the `Group` slicer should ONLY display the 6 Customer groups—not `EMPLOYEE` or `VENDOR - VP`. Separate tables guarantee each sheet's slicers show only its own domain items.
> 2. **Shared Group Overlap:** `RETAIL - CUSTOMER` belongs to both `Customer Report` and `Retail & Ecommerce`. Separate referenced queries let `RETAIL - CUSTOMER` appear in both reports cleanly without duplicating rows inside a single table.

> **Troubleshooting Tip (Privacy Levels Prompt):** When referencing a query in Excel, Power Query may show a *"Please specify how to connect / Privacy Levels"* popup. Go to **Data → Get Data → Query Options → Current Workbook → Privacy** and select **Ignore the Privacy Levels and potentially improve performance**.

### Step 2.4: Create `PQ_Dim_Customer_Account` (For the Customer `Account Description` Slicer)

In the current ERP snapshot, all 82 Customer rows sit under `SUNDRY DEBTORS`. However, the Customer `Account Description` slicer must also display **`SUNDRY CREDITORS FOR GOODS`** and **`SUNDRY CREDITORS FOR SERVICE AND EXPENSES`** (dimmed when zero rows exist, and active whenever future customer data uses those heads).

1. Go to **Data → Get Data → From Other Sources → Blank Query** → open **Home → Advanced Editor** and paste:
   ```powerquery
   let
       Source = #table(
           type table [#"Account Description" = text],
           {
               {"SUNDRY DEBTORS"},
               {"SUNDRY CREDITORS FOR GOODS"},
               {"SUNDRY CREDITORS FOR SERVICE AND EXPENSES"}
           }
       )
   in
       Source
   ```
2. Rename the query to `PQ_Dim_Customer_Account` and **Close & Load To… → Table** at `Data_Staging!$BI$1` (`tblDimCustAcct`) **AND check "Add this data to the Data Model"**.

Finally, right-click the `Data_Staging` tab at the bottom → **Hide** (so end users only see the 5 report tabs).

---

## Part 3: Building Relationships & DAX Measures in Power Pivot

Go to **Power Pivot → Manage** (if the Power Pivot tab isn't visible, enable it via **File → Options → Add-ins → Manage: COM Add-ins → Go → check Microsoft Power Pivot for Excel**).

You will see 5 tabs inside the Power Pivot Data Model window: `tblCustomer`, `tblEmployee`, `tblRetailEcom`, `tblVendor`, and `tblDimCustAcct`.

### Step 3.1: Link `tblDimCustAcct` to `tblCustomer` (Diagram View)
1. Click **Home → Diagram View** in the Power Pivot window.
2. Drag `Account Description` from **`tblDimCustAcct`** onto `Account Description` in **`tblCustomer`**.
3. This creates a **1-to-Many (`1` → `*`) Star-Schema relationship** so the `Account Description` slicer on `Customer Report` can show all 3 ledger descriptions (`SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, and `SUNDRY CREDITORS FOR SERVICE AND EXPENSES`) while still filtering `tblCustomer` cleanly!

### Why Do We Need DAX Measures Instead of Dragging `Outstanding Amount` Directly?

If you drag `Outstanding Amount` straight into a PivotTable's **Values** area, Excel gives you **one** column (`Sum of Outstanding Amount`), which mixes receivables and advances together. Using `CALCULATE` in DAX lets us split one column into **two** (or **four** for `Grand Summary`) dynamic columns that still obey every Slicer click!

### Measures to Create (In Power Pivot → Measures → New Measure)

1. **On `tblCustomer`** (create 6 measures):
   - `Cust_Amt_Pos`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0)
     ```
     *(Format: General — leaves integers clean like `18533` and preserves decimals like `-198839.38`)*
   - `Cust_Amt_Neg`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0)
     ```
   - `Cust_Pos_LE90`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0, tblCustomer[DD] <= 90)
     ```
   - `Cust_Pos_GT90`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] > 0, tblCustomer[DD] > 90)
     ```
   - `Cust_Neg_LE90`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0, tblCustomer[DD] <= 90)
     ```
   - `Cust_Neg_GT90`:
     ```dax
     =CALCULATE(SUM(tblCustomer[Outstanding Amount]), tblCustomer[Outstanding Amount] < 0, tblCustomer[DD] > 90)
     ```

2. **On `tblVendor`** (create the exact same 6 measures, replacing `tblCustomer` with `tblVendor` and prefix `Cust_` with `Vend_`):
   - `Vend_Amt_Pos`, `Vend_Amt_Neg`, `Vend_Pos_LE90`, `Vend_Pos_GT90`, `Vend_Neg_LE90`, `Vend_Neg_GT90`

3. **On `tblEmployee`** (create the exact same 6 measures, replacing `tblCustomer` with `tblEmployee` and prefix `Cust_` with `Emp_`):
   - `Emp_Amt_Pos`, `Emp_Amt_Neg`, `Emp_Pos_LE90`, `Emp_Pos_GT90`, `Emp_Neg_LE90`, `Emp_Neg_GT90`

4. **On `tblRetailEcom`** (create 2 detail measures, since Retail & E-Commerce is not a separate section on `Grand Summary`):
   - `Retail_Amt_Pos`, `Retail_Amt_Neg`

> **Why must measure names have prefixes (`Cust_`, `Vend_`, `Emp_`, `Retail_`)?**
> In a Power Pivot Data Model, every measure name must be unique across the entire workbook. We give each table a unique DAX name (`Cust_Amt_Pos`), and then **inside each PivotTable**, we rename the column header caption to simply `Amount +` and `Amount -`!

---

## Part 4: Step-by-Step Build of Every Output Sheet (Every Cell, Formula & PivotTable)

Create the 5 visible tabs in this exact order:
1. `Grand Summary`
2. `Customer Report`
3. `Vendor Report`
4. `Employee Report`
5. `Retail & Ecommerce`

On **all 5 sheets**, go to **View → uncheck Gridlines** (clean dashboard canvas) and set **Page Layout → Orientation → Landscape** and **Width/Height → 1 page** (so printing or PDF export fits cleanly on 1 page).

---

### Sheet 1: `Grand Summary` (Executive Overview)

**Why build `Grand Summary`?** Before diving into 251 individual party rows, a CFO/manager wants a single-glance summary of total receivables (`Amt +`) vs payables/advances (`Amt -`), split by **within 90 days (`<90 D`)** vs **overdue over 90 days (`>90 D`)**, grouped by accounting ledger (`Account Description`).

#### Step-by-Step Cell Construction:
1. **Row 1 (Timestamps):**
   - Select `A1:C1` → **Merge & Center** (Left-aligned, Bold, size 8) → enter formula:
     ```excel
     =INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))
     ```
     *Why `INDEX/MATCH` instead of `=Data_Staging!B6`?* If a future ERP export adds a new search criterion row above `Time Stamp`, a direct cell reference breaks, whereas `INDEX/MATCH` always finds the row labeled `"Time Stamp"`.
   - Select `G1:I1` → **Merge & Center** (Dark blue text, Bold, size 8) → enter formula:
     ```excel
     ="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")
     ```
     *Why `NOW()`?* Automatically stamps the exact date and time the Excel workbook was last refreshed/recalculated.

2. **Row 2 (Section Banners):**
   - Merge `A2:E2` and type `VENDOR`
   - Leave Column `F` narrow (`width 2.5`) as a visual spacer
   - Merge `G2:K2` and type `CUSTOMER`
   - Leave Column `L` narrow (`width 2.5`) as a visual spacer
   - Merge `M2:Q2` and type `EMPLOYEE`
   - Format all 3 banners: soft grey-blue fill (`#D9E0E6`), bold, centered, thin borders.

3. **Row 3 (Three Side-by-Side PivotTables):**
   - **PivotTable 1 (`A3`, VENDOR):**
     - **Insert → PivotTable → From Data Model** → Location: `Grand Summary!$A$3`.
     - **Rows:** `tblVendor[Account Description]`
     - **Values:** `Vend_Pos_LE90`, `Vend_Pos_GT90`, `Vend_Neg_LE90`, `Vend_Neg_GT90`
     - Rename the 4 Value column captions (click header or **Value Field Settings → Custom Name**) to:
       `Amt + (<90 D)`, `Amt + (>90 D)`, `Amt - (<90 D)`, `Amt - (>90 D)`.
   - **PivotTable 2 (`G3`, CUSTOMER):**
     - Same steps at `Grand Summary!$G$3` using `tblCustomer`.
   - **PivotTable 3 (`M3`, EMPLOYEE):**
     - Same steps at `Grand Summary!$M$3` using `tblEmployee`.

4. **PivotTable Layout & Number Formatting on `Grand Summary`:**
   - For all 3 PivotTables: **Design → Report Layout → Show in Tabular Form**, **Subtotals → Do Not Show Subtotals**, **Grand Totals → Off for Rows and Columns**, and **PivotTable Analyze → uncheck `+/- Buttons`**.
   - **Number Formatting:**
     - On `VENDOR` and `CUSTOMER`, set positive measures (`Amt +`) to Indian comma format:
       ```text
       [>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;#,##0
       ```
       and negative measures (`Amt -`) to:
       ```text
       [<=-10000000]-##\,##\,##\,##0;[<=-100000]-##\,##\,##0;#,##0
       ```
       *Why custom Indian commas?* Standard Excel uses million/billion (`14,189,374`), whereas Indian accounting MIS reads Lakhs and Crores (`1,41,89,374`, `-2,29,76,911`).
     - On `EMPLOYEE`, set format to `0` (plain integers like `10000`, `75500`, `-4387`, matching `GRAND SUMMERY.pdf`).
   - **Colors:** Dark charcoal (`#222B35`) with white bold text on Row 3 headers; soft blue (`#DDEBF7`) on `VENDOR` and `CUSTOMER` data rows; soft grey (`#EDEDED`) on `EMPLOYEE` data rows.

---

### Sheets 2–5: Detail Reports (`Customer Report`, `Vendor Report`, `Employee Report`, `Retail & Ecommerce`)

All 4 detail sheets follow the **exact same blueprint**. Below is the step-by-step build for `Customer Report`—then repeat for the other 3 sheets using their corresponding Data Model table!

#### Step 4.1: Build the Top Header & Dynamic KPI Box (Rows 1–2)

1. **`A1:C1` (Merged):**
   ```excel
   =INDEX(tblSearchCriteria[Value],MATCH("Time Stamp",tblSearchCriteria[Criterion],0))
   ```
2. **`D1:F1` (Merged):**
   ```excel
   ="Last Run on - "&TEXT(NOW(),"dd-mm-yyyy hh:mm")
   ```
3. **`G1:H1` (Merged):**
   - Type `Outstanding Amount :`
   - Fill: Dark charcoal (`#222B35`), Font: White, Bold, Size `8`, Centered.
4. **`G2` and `H2` (Dynamic Slicer-Aware Totals):**
   - In `G2`, type:
     ```excel
     =SUBTOTAL(9,G4:G1000)
     ```
   - Drag `G2` right to `H2` (or type `=SUBTOTAL(9,H4:H1000)` in `H2`).
   - **Why `SUBTOTAL(9, G4:G1000)` down to row 1000?**
     1. We put the KPI box **above** the table (like a dashboard card) and turn PivotTable Grand Totals **OFF** so users don't have to scroll to row 120 to see the total.
     2. `SUBTOTAL(9, ...)` ignores hidden rows and dynamically recalculates the visible sum whenever you click any Slicer!
     3. Extending to row `1000` ensures that even if future ERP imports grow from 118 vendors to 500 vendors, the formula still captures every row. *(Make sure Grand Totals are OFF on the PivotTable—otherwise `SUBTOTAL` would double-count the Grand Total row!)*
   - **Number Format for `G2`:**
     ```text
     [>=10000000]"₹ "* ##\,##\,##\,##0;[>=100000]"₹ "* ##\,##\,##0;"₹ "* #,##0
     ```
   - **Number Format for `H2`:**
     ```text
     [<=-10000000]"₹ "* -##\,##\,##\,##0;[<=-100000]"₹ "* -##\,##\,##0;"₹ "* #,##0
     ```
     Then select `H2` → **Home → Conditional Formatting → Highlight Cells Rules → Greater Than…** → type `-99999.99` → **Custom Format → Number → Custom**:
     ```text
     [<0]"₹ "* -#,##0;"₹ "* 0
     ```
     *Why this extra rule on `H2`?* Excel allows max 3 sections in a base NumberFormat (`>= 1 Cr`, `>= 1 Lakh`, fallback). On `Employee Report` (`-9,392`) and `Retail & Ecommerce` (`-3,492`), the negative value is under 1 Lakh, so without this rule Excel prints `-₹ 9,392` instead of `₹ -9,392`.
   - Shade `G2:H2` light steel blue (`#D9E1F2`), Bold, thin borders.

#### Step 4.2: Build the Tabular PivotTable (Starting at `A3`)

1. Click `A3` → **Insert → PivotTable → From Data Model**.
2. Drag fields from that sheet's table (`tblCustomer` / `tblVendor` / `tblEmployee` / `tblRetailEcom`):
   - **Rows** *(must be in this exact top-to-bottom order)*:
     1. `Site`
     2. `Group`
     3. `Category`
     4. `Code`
     5. `Name`
     6. `DD`
   - **Values**:
     1. `<Prefix>_Amt_Pos` → rename **Custom Name** to `Amount +` (Number Format: `General`)
     2. `<Prefix>_Amt_Neg` → rename **Custom Name** to `Amount -` (Number Format: `General`)
3. **Why these exact PivotTable Design settings?**
   - **Design → Report Layout → Show in Tabular Form:** Puts each field (`Site`, `Group`, `Category`, `Code`, `Name`, `DD`) into its own separate column (`A` through `F`) instead of stacking them into one indented column.
   - **Design → Report Layout → Repeat All Item Labels:** By default, Excel leaves `SMJ_AMTA` blank on rows 2, 3, 4... Repeating labels makes every row self-contained, readable, and easy to copy/audit.
   - **Design → Subtotals → Do Not Show Subtotals:** Prevents cluttering the list with 50 subtotal rows after every `Code` and `Category`.
   - **Design → Grand Totals → Off for Rows and Columns:** Prevents double-counting in `SUBTOTAL(9, G4:G1000)` at the top.
   - **PivotTable Analyze → uncheck `+/- Buttons`:** Removes expand/collapse `+`/`-` icons so the table looks clean like a printed MIS report.
4. Format Row 3 (`A3:H3`) with light steel blue fill (`#D9E1F2`), Bold, Centered, thin borders. Bold columns `A`, `B`, `D`, `F` in rows `4–500` and center `F` (`DD`).

#### Step 4.3: Apply Dynamic Conditional Formatting (So Filtering Never Leaves Empty Green Boxes!)

If you color `G4:H120` manually with the Paint Bucket, clicking a Slicer that shrinks the table to 5 rows leaves 115 ugly green empty boxes below the table! Instead, use **formula-based Conditional Formatting**:

1. **Dynamic Borders on Populated Rows:**
   - Select **`A4:H500`** (make sure **`A4`** is the active white cell!).
   - Go to **Home → Conditional Formatting → New Rule → Use a formula to determine which cells to format**.
   - Type formula: `=LEN($A4)>0`
   - Click **Format → Border → Outline & Inside** (thin grey `#BFBFBF`) → OK.
   - Open **Conditional Formatting → Manage Rules…** and **UNCHECK `Stop If True`**!
   - *Why uncheck `Stop If True`?* If `Stop If True` stays checked on `A4:H500`, Excel stops evaluating formatting rules on columns `F`, `G`, and `H`, and your green shading and `DD` heat map will disappear!

2. **Dynamic Soft Green Shading on `Amount +` and `Amount -`:**
   - Select **`G4:H500`** (make sure **`G4`** is the active cell).
   - **New Rule → Use a formula**: `=LEN($A4)>0`
   - Click **Format → Fill** → soft green (`#E2EFDA`) → OK.
   - In **Manage Rules…**, **UNCHECK `Stop If True`**.

3. **Aging Heat Map on `DD` (`OverDue Days`):**
   - Select the populated `DD` cells (`F4:F85` on Customer, `F4:F121` on Vendor, etc.).
   - Go to **Home → Conditional Formatting → Color Scales → More Rules…** → **3-Color Scale**:
     - Minimum (`Lowest Value`): White (`#FFFFFF`)
     - Midpoint (`50` Percentile): Soft Green (`#B4E5C6`)
     - Maximum (`Highest Value`): Warm Amber (`#FFC066`)
   - *Why add this heat map?* Your eye immediately spots extreme overdue risks—like `1364` days (`EMARK ENERGISERS`) or `678` days (`INDAR PLASTIC WORKS`)—without reading every single number!

---

## Part 5: Adding & Understanding All 7 Slicers

Click inside the PivotTable (`A4`) → **PivotTable Analyze → Insert Slicer** → check these **7 fields**, and arrange them starting in Column `J`:

### Why Each of the 7 Slicers Is Included

| # | Slicer Name | Layout Position | Columns | Why Management Needs This Slicer (Real MIS Use Case) |
|---|---|---|---|---|
| 1 | **`Site`** | Top Row, Left (`J1`) | `2` (Customer/Emp), `3` (Vendor), `1` (Retail) | Filter cash/credit exposure by factory or plant (`SMJ_AMTA` vs `SMJ_KDP` vs `SMJ_BRLI`) for branch managers. |
| 2 | **`(+ -)`** | Top Row, Right of `Site` | `2` (`( - )`, `( + )`) | One-click toggle between **Receivables / Advances Paid `( + )`** and **Payables / Advances Received `( - )`**. |
| 3 | **`Group`** | Row 2, Col 1 | `1` | Isolate a specific business division (e.g., `VENT PLUG_B2B` vs `AGARBATTI_CAMPHOR`, or `VENDOR - VP` vs `VENDOR - CAMPHOR`). |
| 4 | **`Category`** | Row 2, Col 2 | `1` | Drill into trade channel or expense type (e.g., `CREDIT CARD` liabilities, `SUBCON` contractors, `EXPORT` parties, `DISTRIBUTOR`). |
| 5 | **`Day Range`** | Row 2, Col 3 (Top) | `1` | Standard 5-step aging filter (`1. <30`, `2. >30 to <60`, `3. >60 to <120`, `4. >120 to <180`, `5. >180 Days`) for collections follow-up. |
| 6 | **`Day Range 90`** | Row 2, Col 3 (Below `Day Range`) | `1` | Instant 90-day risk cutoff (`< 90 Days` vs `> 90 Days`), matching the 90-day split on `Grand Summary`. |
| 7 | **`Account Description`** | Row 2, Col 4 | `1` | Filter by General Ledger account head. *(On **`Customer Report`**, insert this slicer from **`tblDimCustAcct[Account Description]`** instead of `tblCustomer` so `SUNDRY DEBTORS`, `SUNDRY CREDITORS FOR GOODS`, and `SUNDRY CREDITORS FOR SERVICE AND EXPENSES` are all visible. On `Employee Report` and `Vendor Report`, insert it from `tblEmployee` / `tblVendor` to separate `LOAN STAFF` vs `LOAN WORKERS` or `SUNDRY CREDITORS FOR GOODS` vs `SERVICE AND EXPENSES`.)* |

---

## Part 6: Adding Macro Navigation & PDF Export Buttons (`Page Up`, `Page Down`, `PDF`)

Every detail sheet (**`Customer Report`**, **`Vendor Report`**, **`Employee Report`**, **`Retail & Ecommerce`**) gets **3 interactive macro buttons**—while **`Grand Summary`** does **not** get them because it is a compact 11-row executive overview that fits on one screen without scrolling.

### Why These 3 Buttons Matter in MIS Workbooks
1. **`Page Up` & `Page Down`:** Sheets like `Vendor Report` (`118` rows) and `Customer Report` (`82` rows) span multiple screens. Adding one-click `Page Up` and `Page Down` buttons—and freezing Rows 1–3 at cell `A4`—lets managers jump up and down smoothly without losing sight of the top KPI bar or column headers.
2. **`PDF` (Select Range & Download):** Managers frequently ask for a filtered subset (e.g., just `SMJ_AMTA` vendors or rows `1–35`) as a PDF attachment. Clicking **`PDF`** lets the user select any range on screen and immediately save/download it as a formatted Landscape PDF.

### Step 6.1: Save as Macro-Enabled Workbook (`.xlsm`)
- Standard `.xlsx` files **strip out VBA macros** on save. Before adding macros, click **File → Save As** and change **Save as type** to **Excel Macro-Enabled Workbook (`*.xlsm`)** (e.g., `Output/Party_Advance_Report.xlsm`).

### Step 6.2: Add the VBA Macros (`modNavigationAndPDF`)
1. Enable the **Developer** tab if hidden (**File → Options → Customize Ribbon → check `Developer` → OK**).
2. Click **Developer → Visual Basic** (or press **`Alt + F11`**).
3. In the VBA Editor, click **Insert → Module** and paste:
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
   - **Why `Type:=8` in `Application.InputBox`?** In Excel VBA, `Type:=8` turns an InputBox into a **live Range Picker**, allowing the user to click and drag across cells on the sheet before clicking OK.
   - **Why `IgnorePrintAreas:=True`?** Ensures Excel exports *only* the range the user selected, ignoring any previous print area saved on the sheet.

### Step 6.3: Create the 3 Buttons & Freeze Panes on All 4 Detail Sheets
Repeat on **`Customer Report`**, **`Vendor Report`**, **`Employee Report`**, and **`Retail & Ecommerce`** *(skip `Grand Summary`)*:
1. Click **Insert → Illustrations → Shapes → Rectangle: Rounded Corners** and draw 3 sleek buttons side-by-side in **Rows 1–2** to the right of the `(+ -)` slicer.
2. Type the exact button labels:
   - Button 1: **`Page Up`**
   - Button 2: **`Page Down`**
   - Button 3: **`PDF`**
3. Assign macros (**Right-click each button → Assign Macro…**):
   - **`Page Up`** → `Macro_PageUp`
   - **`Page Down`** → `Macro_PageDown`
   - **`PDF`** → `Macro_ConvertToPDF`
4. Click cell **`A4`** → go to **View → Freeze Panes → Freeze Panes**.
   - *Why freeze at `A4`?* When you click `Page Down`, Rows 4+ scroll smoothly while Rows 1–3 (`Outstanding Amount` totals, PivotTable headers, `Site`/`(+ -)` slicers, and your `Page Up`, `Page Down`, and `PDF` buttons) remain locked at the top of your screen!

---

## Part 7: Common Student Mistakes Checklist

- **Mistake 1: Using `SUM` instead of `SUBTOTAL(9, ...)` or leaving PivotTable Grand Totals ON.**
  If Grand Totals are ON, `=SUBTOTAL(9, G4:G1000)` will still work ONLY if you exclude the Grand Total row—turning Grand Totals **OFF** makes `SUBTOTAL` 100% safe at any table length.
- **Mistake 2: Leaving `Stop If True` checked in Conditional Formatting.**
  Borders on `A4:H500` will block green fill on `G4:H500` and the `DD` color scale unless `Stop If True` is unchecked.
- **Mistake 3: Selecting `A1` while typing `=LEN($A4)>0` for `A4:H500`.**
  Always verify the active cell is `A4` when applying a row-4 formula rule across `A4:H500`, otherwise every row shifts by 3 rows!
- **Mistake 4: Filtering `Party Type` instead of `Party Group`.**
  `Supplier/Customer` mixes customers and vendors together; always segment by `Party Group`.
- **Mistake 5: Forgetting to uncheck `(blank)` on `Accounting site` in Power Query.**
  Leaves Row 254 (`-8,507,726.57`) in the data and doubles your negative totals!
