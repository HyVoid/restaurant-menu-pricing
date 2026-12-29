# Restaurant Menu Pricing Calculator, Modifier Configuration & POS Staging Excel Template

<img width="1920" height="1032" alt="image" src="https://github.com/user-attachments/assets/45a7c5cb-ec7e-4744-a38b-e705561fe0d6" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Format: Excel Workbook + Browser Trial](https://img.shields.io/badge/Format-Excel%20Workbook%20%2B%20Browser%20Trial-2251FF)
![Tool Type: Restaurant Menu Management & POS Pricing](https://img.shields.io/badge/Tool-Restaurant%20Menu%20Management%20%26%20POS%20Pricing-051C2C)
![Architecture: Formula-Driven No-VBA](https://img.shields.io/badge/Architecture-Formula--Driven%20No--VBA-success)

A **Restaurant Menu Pricing Calculator, Modifier Configuration Database, and Pre-POS Staging Excel Workbook (`.xlsx`)** built for independent restaurants, pizzerias, cafes, QSR operators, POS administrators, and hospitality consultants. It organizes multi-size menus, globally reusable ingredients, recipe-aware included-ingredient pricing, whole- and half-pizza placement multipliers, Min/Max customer selection rules, live order price simulation, and automated POS readiness validation inside one formula-driven, macro-free Microsoft Excel workbook.

**Try the workflow:** [Open the Interactive Browser Trial Experience](https://hyvoid.github.io/restaurant-menu-pricing/). Explore a representative order-pricing workflow in your browser to see how size tiers, half-topping multipliers, and included specialty ingredients interact. This browser trial demonstrates the problem-solving process; it does not include the full 13-worksheet relational Excel architecture, reusable modifier master database, automated QA dashboard, or `READY_FOR_POS` export table.

**Use the Excel workbench:** [Get the Restaurant Menu Pricing & POS Staging Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template). Maintain your complete menu locally, update ingredient prices in one place across dozens of items, simulate complex custom orders, and validate POS readiness before uploading to Toast, Square, Clover, Lightspeed, or custom POS systems.

---

## Browser Demo vs. Excel Workbook at a Glance

The **Browser Demo** (hosted via GitHub Pages) is a lightweight trial experience that lets you test how size tiers, included ingredients, portion levels, and half-pizza rules calculate a single order before adopting the spreadsheet. The **Excel Workbook (`.xlsx`)** is the complete offline operational system structured across **13 interconnected worksheets** (`00_Param_Config` through `12_Dashboard`) covering master data, relational modifier pricing, selection rules, order simulation, POS export staging, and configuration health monitoring.

| Capability / Component | Browser Demo (Trial Experience) | Excel Workbook (`.xlsx`) |
| :--- | :---: | :---: |
| **Best For** | Testing how conditional modifier and half-topping pricing rules work on a sample order | Maintaining a complete restaurant menu master, validating custom orders, and staging clean POS imports |
| **Access & Format** | Free browser walkthrough (no installation or signup required) | Local Microsoft Excel `.xlsx` workbook (available via [Theseus Workshop](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template)) |
| **Privacy & Offline Use** | Runs in a web browser; use fictional menu items and prices only | Runs offline on your local computer; menu lists, recipes, and pricing strategies stay in your own files |
| **Save & Multi-Season / Multi-Store Reuse** | Session-based trial only; does not archive store menus | Save permanent local master files and duplicate cleanly for seasonal menus or additional locations |
| **Centralized Parameters & Tax Rules** | Representative preset rules | Dedicated `00_Param_Config` sheet controlling currency, tax rate, whole/half factors, premium surcharges, and conditional pricing matrix |
| **Menu & Multi-Size Master Database** | Single-item test selection | Relational `01_Menu_Categories`, `02_Menu_Items`, and `03_Item_Sizes` tables with unique composite keys |
| **Reusable Modifier Library & 6-Way Pricing** | Representative calculation demo | Full `04_Modifier_Groups`, `05_Modifiers`, and `06_Modifier_Pricing` engine deriving Whole, Left, and Right prices automatically |
| **Included Specialty Ingredients & Min/Max Rules** | Basic preview | Dedicated `07_Default_Modifiers`, `08_Group_Assignment`, and `09_Selection_Rules` controlling category/item inheritance and order guardrails |
| **Interactive Order Price Simulator** | Representative single-order preview | Dedicated `10_Order_Test` validating selections, portion levels, placement, tax, and rule compliance |
| **POS Export Staging & Health Dashboard** | — | Dedicated `11_POS_Export` (`READY_FOR_POS` vs. `HOLD_CHECK_ERROR`) and `12_Dashboard` anomaly monitor |
| **Formula Transparency & Macro-Free Design** | Fixed web interface | Inspectable native modern Excel formulas (`LET`, `FILTER`, `XLOOKUP`, `COUNTIFS`, `UNIQUE`, `SUMIFS`); zero VBA macros |

*Note: Current pricing, licensing, and delivery details for the Excel workbook are listed on the [official product page](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template).*

---

## What It Helps You Track

Whenever a menu combines multiple sizes, customizable toppings, specialty recipes, and online ordering rules, flat spreadsheets and ad-hoc POS edits quickly drift out of sync. This workbook connects your menu structure, pricing rules, and validation checks to solve six recurring operational problems:

| User Question / Menu Management Pain Point | What the Workbook Handles | Result or Decision Supported |
| :--- | :--- | :--- |
| **How do we organize multi-size dishes without repeating rows across files?** | Separates categories (`01_Menu_Categories`), products (`02_Menu_Items`), and sizes (`03_Item_Sizes`) with unique `Item_ID\|Size_ID` composite keys. | Maintains one clean menu master where adding a size or updating availability stays structured across the entire workbook. |
| **How do we update an ingredient price across 30+ menu items without missing one?** | Stores each ingredient once in `05_Modifiers` and links modifier groups at either category or item level (`08_Group_Assignment`). | Updating one modifier price in `06_Modifier_Pricing` cascades automatically to every linked dish and test order. |
| **How do we stop double-charging customers for included specialty ingredients?** | Maps built-in specialty toppings in `07_Default_Modifiers` and applies the conditional pricing matrix in `00_Param_Config`. | Charges $\$0.00$ for standard included portions (`Normal` / `Light`) and applies upgrade fees only when customers select `Extra` or `Double`. |
| **How do we price Whole, Left-Half, and Right-Half toppings consistently?** | Derives Left-Half and Right-Half charges from Whole-portion rates using centralized placement factors (`00_Param_Config` & `06_Modifier_Pricing`). | Eliminates cashier guesswork and produces penny-accurate half-and-whole pricing across every size tier. |
| **How do we prevent invalid custom orders from reaching the kitchen?** | Enforces Minimum, Maximum, Required, and Multi-Select rules in `09_Selection_Rules` and checks them inside `10_Order_Test`. | Catches missing required choices (e.g., crust or side) and uncapped free add-ons before menu launch. |
| **How do we verify menu completeness before uploading to a live POS?** | Audits master-data links, missing size prices, and rule conflicts in `12_Dashboard` and gates `11_POS_Export`. | Separates clean `READY_FOR_POS` records from `HOLD_CHECK_ERROR` items before pushing updates to Toast, Square, Clover, or Lightspeed. |

---

## Quick Start Workflow

The workbook uses a structured relational workflow—**Global Parameters -> Master Data -> Relationship & Selection Rules -> Simulation, QA & POS Export**—so you can configure and validate a menu in four steps:

### Step 1: Configure Store-Wide Pricing Rules (`00_Param_Config`)

Set your currency symbol, local sales tax rate, Left-Half / Right-Half / Whole pricing factors (e.g., $0.50$ or $0.60$ for half-pizza toppings), premium modifier surcharge, warning thresholds, and conditional pricing multipliers for included versus non-included ingredients.

### Step 2: Populate Categories, Dishes, Sizes & Reusable Modifiers (`01`–`06`)

Enter or paste your menu hierarchy into `01_Menu_Categories`, `02_Menu_Items`, and `03_Item_Sizes`. Build your reusable modifier groups (`04_Modifier_Groups`), ingredients (`05_Modifiers`), and base modifier prices by size and portion (`06_Modifier_Pricing`).

### Step 3: Map Specialty Ingredients, Assign Rules & Simulate Orders (`07`–`10`)

Tag standard built-in ingredients for specialty dishes in `07_Default_Modifiers`, attach modifier groups at category or product level in `08_Group_Assignment`, and set Min/Max/Required guardrails in `09_Selection_Rules`. Then run real customer scenarios inside `10_Order_Test`—checking sizes, Left/Right placement, `Extra` upgrades, rule compliance, and post-tax totals.

### Step 4: Resolve Red Flags & Stage Clean POS Imports (`12_Dashboard` & `11_POS_Export`)

Review `12_Dashboard` to clear any flagged configuration anomalies (missing size prices, invalid IDs, empty categories, or conflicting Min/Max rules). Once all checks pass, use the standardized `READY_FOR_POS` rows in `11_POS_Export` to prepare your POS upload.

> **Browser Demo vs. Full Excel Scope:** You can test a simplified version of Step 3's single-order calculation (size, included status, portion, half-placement, and tax) in the [Interactive Browser Trial Experience](https://hyvoid.github.io/restaurant-menu-pricing/). Full 13-sheet master-data management, category/item inheritance, Min/Max rule validation, `12_Dashboard` monitoring, and `11_POS_Export` staging require the [Excel Workbook (`.xlsx`)](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template).

---

## The Business Logic & Methodology

### The Industry Logic Behind Restaurant Modifier Pricing (and 5 Costly Blind Spots)

> **Core Principle:** As soon as a menu includes sizes, customizable toppings, specialty recipes, and fractional placements, menu pricing stops being a flat list—it becomes a **six-way interaction model** (Product & Size, Included vs. Add-On Status, Portion Intensity, Placement, Ingredient Tier, and Selection Guardrails/Tax). Managing that model with static cells almost guarantees margin leaks or checkout errors.

Independent restaurants and pizzerias repeatedly encounter five costly blind spots when maintaining menus in ad-hoc spreadsheets or editing directly inside a live POS backend:

#### 1. The "Update Once, Miss Five Places" Blind Spot

* **What happens in practice:** Wholesale cheese, bacon, or protein costs jump, so a manager updates "Extra Bacon" on the Burgers tab and forgets to update it on Pizzas, Salads, Sandwiches, and Breakfast Bowls.
* **Why the common approach fails:** Flat menu sheets duplicate the same ingredient name and price across dozens of independent rows with no central master record.
* **The consequence:** Outdated add-on prices silently erode food-cost margins across unedited categories for months.
* **How this workbook addresses it:** `05_Modifiers` and `06_Modifier_Pricing` establish a Single Source of Truth for every reusable ingredient, linked to dishes via `08_Group_Assignment` so one price update propagates automatically.

#### 2. The "Specialty Item Double-Charge" Blind Spot

* **What happens in practice:** A customer orders a Large Hawaiian Pizza ($\$18.00$, which already includes Ham and Pineapple) and asks for **Extra Pineapple on the Left Half**. A misconfigured flat rule either charges the customer for standard pineapple all over again or bills a full whole-pizza add-on ($\$2.00$–$\$4.00$); alternatively, staff waive the charge entirely to avoid mental math.
* **Why the common approach fails:** Basic spreadsheets treat every modifier click as a net-new purchase, unable to distinguish keeping an included ingredient ($\$0.00$) from upgrading an included ingredient (`Extra` or `Double`).
* **The consequence:** Overcharging erodes customer trust and causes abandoned online carts; waiving upgrades silently gives away high-margin food cost every shift.
* **How this workbook addresses it:** `07_Default_Modifiers` tags each specialty dish's built-in ingredients, and the conditional pricing matrix in `00_Param_Config` pairs inclusion status with portion level—charging $\$0.00$ for `Normal`/`Light` included portions and applying the configured multiplier only on `Extra`/`Double` upgrades.

#### 3. The "Half-Pizza & Size Matrix Explosion" Blind Spot

* **What happens in practice:** A pizzeria with 25 toppings across 3 sizes (Small, Medium, Large) and 3 placements (Whole, Left, Right) tries to maintain hundreds of manually typed price cells—or lets cashiers estimate half-topping fees at the register.
* **Why the common approach fails:** Maintaining independent fixed prices per placement breaks down as soon as base topping prices change, while informal cashier math produces inconsistent bills.
* **The consequence:** Customers receive inconsistent totals across shifts, and seasonal price updates take hours of tedious hand editing.
* **How this workbook addresses it:** `00_Param_Config` stores centralized Left-Half, Right-Half, and Whole factors (e.g., $0.50$ or $0.60$), allowing `06_Modifier_Pricing` to derive fractional prices automatically from whole-portion rates across every size.

#### 4. The "Impossible Kitchen Ticket" Blind Spot

* **What happens in practice:** An online order arrives in the kitchen missing a required crust selection or stacked with ten free sauces because a Min/Max modifier constraint was missed or conflicted during POS entry.
* **Why the common approach fails:** Without structured group-level constraints checked against active modifiers, invalid combinations slip straight into live ordering channels.
* **The consequence:** Kitchen delays, staff callbacks to customers, voided tickets, and wasted food.
* **How this workbook addresses it:** `09_Selection_Rules` governs Minimum, Maximum, Required, and Multi-Select rules per modifier group, flagging logical conflicts (such as a required group with $\text{Min} = 0$ or $\text{Max}$ exceeding active modifiers) before deployment.

#### 5. The "Customers as QA Testers" Blind Spot

* **What happens in practice:** A manager scans dish names and base prices in a CSV and sends it straight to POS onboarding—discovering during Friday night rush that Medium sizes lack prices, a modifier group is disabled, or tax math is off.
* **Why the common approach fails:** Visual spot-checking catches typos in item names, not broken relational IDs across categories, sizes, default recipes, and modifier rules.
* **The consequence:** Register disputes, failed online checkouts, and emergency POS edits during peak service hours.
* **How this workbook addresses it:** `12_Dashboard` monitors anomalies across five master and rule sheets, and `11_POS_Export` gates every product-size record with `READY_FOR_POS` versus `HOLD_CHECK_ERROR`.

#### Illustrative Order Comparison: Large Hawaiian Pizza + Extra Pineapple (Left Half)

*Illustrative assumptions:* Large Hawaiian Pizza base price $= \$18.00$ (includes Ham and Pineapple), Whole-pizza Pineapple add-on $= \$2.00$, Left-Half factor $= 0.50$, Included + Extra multiplier $= 1.00$, Sales tax $= 8.00\%$.

| Pricing Approach | What Happens in Calculation | Final Total | Operational Effect |
| :--- | :--- | :---: | :--- |
| **Misconfigured Flat Rule** | Ignores included status or ignores Left-Half placement, charging a full $\$2.00$ or $\$4.00$ add-on | $\$21.60\text{–}\$23.76$ | Customer feels overcharged; checkout friction or cart abandonment |
| **Informal Cashier Waiver** | Staff skips the upgrade charge to avoid mental math on included + extra + half | $\$19.44$ | Unbilled ingredient cost leaks margin shift after shift |
| **This Workbook (`10_Order_Test`)** | Recognizes Pineapple as included (`Normal` $= \$0.00$), applies `Extra` multiplier ($1.00$) and Left-Half factor ($\$2.00 \times 0.50 = \$1.00$), then adds $8\%$ tax | **$\$20.52$** | Consistent, verifiable checkout total validated prior to POS upload |

---

### Why Understanding Modifier Pricing Is Easy — But Applying It Yourself Breaks Down

Every restaurant operator understands conceptually that included toppings should not be billed twice and half-toppings should cost less than whole toppings. Implementing those rules accurately inside a DIY spreadsheet breaks down because six variables must remain synchronized across every menu edit:

| Interacting Factor | What Goes Wrong in a DIY Spreadsheet / Manual Process | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Product-to-Size Relational Integrity** | Adding a new size expands horizontal columns across the product table or creates unlinked rows with missing base prices. | Separates `02_Menu_Items` from `03_Item_Sizes` using composite `Item_ID\|Size_ID` lookup keys validated by `12_Dashboard`. |
| **Reusable Modifiers Across Categories** | Copying topping lists onto every dish sheet creates duplicate spellings and missed updates when food costs rise. | Centralizes ingredients in `05_Modifiers` and attaches `04_Modifier_Groups` at either `Category` or `Item` scope in `08_Group_Assignment`. |
| **Conditional Included vs. Extra Logic** | Nested ad-hoc `IF()` formulas quickly turn unreadable and fail when combining `Included` / `Not Included` with `Light`, `Normal`, `Extra`, and `Double`. | Uses a clean composite lookup table (`00_Param_Config!E3:J10`) paired with `07_Default_Modifiers` (`Item_ID\|Mod_ID`) to return exact multipliers. |
| **Size × Portion × Placement Matrix** | Typing hundreds of fixed Whole/Left/Right cells by hand causes silent drift whenever whole-portion prices change. | Derives Whole, Left, and Right prices in `06_Modifier_Pricing` dynamically from centralized factors in `00_Param_Config`. |
| **Selection Guardrails vs. Active Count** | Disabling out-of-stock toppings leaves modifier groups with `Max` limits exceeding active options or empty required groups. | Cross-checks `04_Modifier_Groups` active counts (`COUNTIFS`) against `09_Selection_Rules` Min/Max limits and flags conflicts automatically. |
| **Pre-POS Readiness Gating** | Exporting an entire spreadsheet directly into a POS imports broken or incomplete rows alongside clean items. | Uses dynamic `FILTER` and `XLOOKUP` logic in `11_POS_Export` to extract available items and label each row `READY_FOR_POS` or `HOLD_CHECK_ERROR`. |

### Everyday DIY Spreadsheets vs. This Workbook

An organized manager can maintain a small one-size menu with no modifiers in a basic spreadsheet. Once sizes, toppings, specialty recipes, and POS onboarding enter the picture, the workflow differences become substantial:

| Real-World Challenge | Common DIY Spreadsheet / Direct POS Editing | How This Workbook Handles It |
| :--- | :--- | :--- |
| **Supplier Cost & Price Updates** | Manually hunting through scattered tabs or clicking through dozens of POS screens one item at a time. | Updates reusable modifier prices once in `06_Modifier_Pricing` and cascades changes across all linked items and test orders. |
| **Testing Complex Custom Orders** | Guessing totals in your head or ringing test tickets directly on a live register after publishing changes. | Simulates multi-modifier, half-and-whole, included-ingredient, and tax calculations offline in `10_Order_Test`. |
| **Enforcing Ordering Rules** | Discovering missing required options or uncapped add-ons only after live customer orders confuse the kitchen. | Documents and validates Min, Max, Required, and Multi-Select constraints in `09_Selection_Rules` before POS configuration. |
| **POS Launch & Seasonal Rollovers** | Sending unverified CSVs to POS support or rebuilding menus from scratch for seasonal changes and new stores. | Audits configuration health in `12_Dashboard`, outputs clean `11_POS_Export` staging records, and duplicates cleanly for new seasons or locations—while leaving final POS field mapping and platform verification under your team's control. |

---

## Who Uses It & Supported Scenarios

### Intended Users

* **Independent Pizzeria & Restaurant Owners:** Standardize multi-size, half-and-whole, and specialty-recipe pricing so staff and online menus charge consistently without leaking margin.
* **QSR, Cafe & Fast-Casual Operators:** Manage build-your-own bowls, burgers, sandwiches, coffee customizations, and combo modifiers in one reusable offline master file.
* **POS Onboarding & Menu Administrators:** Stage, clean, simulate, and QA-check menu tables before uploading into Toast, Square, Clover, Lightspeed, or custom POS databases.
* **Hospitality Consultants & Menu Engineers:** Deliver transparent, auditable menu pricing architectures and demonstrate exact order totals live during client reviews.

### Supported Scenarios

* **Pizza & Specialty Dish Modifier Pricing:** Handling built-in default toppings (`$0` normal / paid `Extra`), Left/Right half placement multipliers, and Standard vs. Premium ingredient surcharges.
* **Pre-Launch POS Menu Staging:** Cleaning categories, sizes, modifier assignments, and Min/Max selection rules prior to a new POS rollout or platform migration.
* **Seasonal Menu & Supplier Inflation Updates:** Updating shared ingredient pricing centrally and verifying all downstream totals before updating live menus.
* **Multi-Unit Menu Standardization:** Duplicating one validated master workbook across additional locations with localized tax rates or store-specific pricing adjustments.

### Scope Boundaries & Limitations

This workbook is an **offline pre-POS menu pricing database, order simulator, and configuration QA staging tool** in Microsoft Excel. Out of the box, it is **not** intended as:

* A live point-of-sale (POS) register, credit card payment processor, or kitchen display system (KDS).
* A live raw-inventory depletion tracker, vendor purchase-order ERP, or FDA nutrition-label generator.
* A direct API connector to Toast, Square, Clover, or Lightspeed (validated `11_POS_Export` records must be formatted or mapped according to your target POS provider's import template, and platform-specific POS behavior must be verified in your POS environment).
* **Excel Version Requirement:** Relies on modern Excel dynamic-array functions (`LET`, `FILTER`, `XLOOKUP`, `COUNTIFS`, `UNIQUE`, `SUMIFS`, and `#` spill references). Requires **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or web); Excel 2016, Excel 2019, and earlier versions without dynamic arrays are not supported.

---

## Technical Details

<details>
<summary><strong>For Excel practitioners, technical reviewers, and collaborators — expand to inspect the 13-sheet architecture, data flow, worked calculation, formulas, and validation rules</strong></summary>

### Workbook Architecture (13 Worksheets Across 5 Functional Modules)

The toolkit is designed as a relational menu configuration database and pricing-validation engine built around three principles: (1) Single Source of Truth for master records, (2) reusable category- and item-level modifier relationships, and (3) automated formula-driven validation and POS staging.

#### 1. Global Parameters & Pricing Rules

| Worksheet | Responsibility |
| :--- | :--- |
| `00_Param_Config` | Centralizes currency, sales tax rate, whole/half pricing factors, premium modifier surcharges, warning thresholds, status identifiers (`B3:B14`), and the conditional pricing matrix (`E3:J10`). |

#### 2. Menu Product Master Data

| Worksheet | Responsibility |
| :--- | :--- |
| `01_Menu_Categories` | Maintains categories, subcategories, display order, active status, and active product counts. |
| `02_Menu_Items` | Stores product identities, descriptions, category links, product types, and availability flags. |
| `03_Item_Sizes` | Stores size-specific base prices connected to parent menu items via composite `Item_ID\|Size_ID` keys. |

#### 3. Reusable Modifiers & Multi-Dimensional Pricing

| Worksheet | Responsibility |
| :--- | :--- |
| `04_Modifier_Groups` | Defines customer-facing modifier groups, active modifier counts, and linked selection rules. |
| `05_Modifiers` | Maintains globally reusable ingredient and modifier master records. |
| `06_Modifier_Pricing` | Stores modifier pricing by `Modifier ID + Size ID + Selection Type`, deriving Whole, Left, and Right placement prices from centralized factors. |

#### 4. Relationship Mapping & Selection Constraints

| Worksheet | Responsibility |
| :--- | :--- |
| `07_Default_Modifiers` | Maps specialty products to their built-in included ingredients (`Item_ID\|Mod_ID`) and default quantities. |
| `08_Group_Assignment` | Assigns modifier groups at either `Category` or `Item` scope. |
| `09_Selection_Rules` | Governs Minimum selections, Maximum selections, Required flags, and Multi-Select permissions per group. |

#### 5. Order Simulation, POS Export & Monitoring

| Worksheet | Responsibility |
| :--- | :--- |
| `10_Order_Test` | Simulates customer selections, evaluates selection-rule compliance, and computes pre-tax and post-tax customer prices. |
| `11_POS_Export` | Dynamically filters available product-size records with base prices, modifier summaries, and `READY_FOR_POS` / `HOLD_CHECK_ERROR` status. |
| `12_Dashboard` | Summarizes six operational KPIs: Active Categories, Available Items (`C4`), Reusable Modifiers, Pricing Rules Count, Total Config Anomalies (`F4`), and POS Ready Items (`G4`). |

### Data Flow

```text
GLOBAL PARAMETERS
00_Param_Config
       |
       v
MENU MASTER DATA                 MODIFIER MASTER DATA
01_Menu_Categories              04_Modifier_Groups
       |                        05_Modifiers
02_Menu_Items                   06_Modifier_Pricing
       |                               |
03_Item_Sizes                          |
       |                               |
       +---------------+---------------+
                       |
                       v
             RELATIONSHIP & RULES
             07_Default_Modifiers
             08_Group_Assignment
             09_Selection_Rules
                       |
          +------------+-------------+
          |            |             |
          v            v             v
       10_Order     11_POS        12_Dashboard
         Test       Export
          |            |             |
          v            v             v
       Price QA    POS Staging   Configuration
                                  Monitoring
```

### Browser Trial Architecture vs. Excel Workbook

The GitHub Pages trial (`https://hyvoid.github.io/restaurant-menu-pricing/`) provides a client-side interactive walkthrough of single-order pricing (size tier, included-ingredient logic, portion level, half-placement multiplier, and sales tax). It does not replicate the 13-worksheet relational Excel schema, reusable modifier database, `08_Group_Assignment` inheritance, `09_Selection_Rules` conflict checking, `12_Dashboard` anomaly counters, or `11_POS_Export` staging output.

### Illustrative Calculation Walkthrough

*Scenario:* Large Hawaiian Pizza ($\$18.00$ base price; Ham and Pineapple included) with **Extra Pineapple** on the **Left Half** (Whole modifier price $= \$2.00$, Left-Half factor $= 0.50$, Sales tax $= 8.00\%$):

```text
Step 1: Check 07_Default_Modifiers -> Pineapple = Included
Step 2: Look up 00_Param_Config multiplier for (Included + Extra) -> 1.00
Step 3: Apply placement factor -> $2.00 * 0.50 = $1.00
Step 4: Modifier Upcharge -> $1.00 * 1.00 = $1.00
Step 5: Pre-Tax Total -> $18.00 + $1.00 = $19.00
Step 6: Final Price (8.00% tax) -> ROUND($19.00 * 1.08, 2) = $20.52
```

### Formula Reference

Core native Excel functions used: `LET`, `FILTER`, `XLOOKUP`, `COUNTIF`, `COUNTIFS`, `UNIQUE`, `SUM`, `SUMIFS`, `IF`, `AND`, `OR`, `ROUND`, `AVERAGEIFS`, and dynamic spill (`#`) references.

*(Note: Some status/warning text strings in the documented reference formulas below reflect implementation labels and should match the language/labels of the delivered workbook.)*

#### 1. Global Parameters (`00_Param_Config`)

| Cell | Parameter | Purpose |
| :--- | :--- | :--- |
| `B3` / `B4` | Currency Symbol / Sales Tax Rate | Presentation label and post-tax customer total calculation |
| `B5` / `B6` / `B7` | Left Half / Right Half / Whole Factors | Derive placement-adjusted modifier pricing from whole rates |
| `B8` | Premium Modifier Surcharge | Configured premium ingredient adjustment |
| `B9` / `B10` | Modifier Group & High Price Warning Thresholds | Anomaly detection bounds |
| `B11` / `B12` | POS Export Availability Baseline / Default Active Status | Filtering baseline across active items and export views |
| `B13` / `B14` | Included Status / Standard Modifier Tier | Keys for conditional pricing matrix (`E3:J10`) |

#### 2. Master Data & Relationship Formula Patterns

```excel
' Category hierarchy (01_Menu_Categories!H3)
=LET(cat_name, FILTER(B3:B100, E3:E100<>""), sub_name, FILTER(F3:F100, E3:E100<>""), cat_name & " > " & sub_name)

' Active product count by subcategory (01_Menu_Categories!I3)
=LET(sub_ids, FILTER(E3:E100, E3:E100<>""), COUNTIFS('02_Menu_Items'!D3:D500, sub_ids, '02_Menu_Items'!G3:G500, '00_Param_Config'!$B$12))

' Category status check (01_Menu_Categories!J3)
=LET(cat_active, FILTER(D3:D100, E3:E100<>""), item_cnt, I3#, IF(cat_active<>'00_Param_Config'!$B$12, "⏸️ 已停用", IF(item_cnt=0, "⚠️ 空分类预警", "✅ 正常")))

' Composite keys
' 03_Item_Sizes:         =Item_ID & "|" & Size_ID
' 07_Default_Modifiers:  =LET(itm_ids, FILTER(A3:A1000, A3:A1000<>""), mod_ids, FILTER(B3:B1000, A3:A1000<>""), itm_ids & "|" & mod_ids)

' Active modifier count per group (04_Modifier_Groups!F3)
=LET(grp_ids, FILTER(A3:A100, A3:A100<>""), COUNTIFS('05_Modifiers'!B3:B500, grp_ids, '05_Modifiers'!E3:E500, '00_Param_Config'!$B$12))

' Group selection-rule lookup (04_Modifier_Groups!G3)
=LET(grp_ids, FILTER(A3:A100, A3:A100<>""), XLOOKUP(grp_ids, '09_Selection_Rules'!A3:A100, '09_Selection_Rules'!B3:B100, -1))
```

#### 3. Order Simulation (`10_Order_Test`), POS Export (`11_POS_Export`) & Health Monitor (`12_Dashboard`)

```excel
' Order Simulator (10_Order_Test)
' E3 (Product Name): =XLOOKUP(B3, '02_Menu_Items'!A3:A500, '02_Menu_Items'!B3:B500 & " (" & '02_Menu_Items'!F3:F500 & ")", "⚠️ 请选择有效商品ID")
' E4 (Base Size Price): =XLOOKUP(B3 & "|" & B4, '03_Item_Sizes'!F3#, '03_Item_Sizes'!D3:D1000, 0)
' E5 (Modifier Upcharge): =SUM(J10#)
' E6 (Pre-Tax Total): =E4 + E5
' E7 (Post-Tax Total): =ROUND(E6 * (1 + '00_Param_Config'!$B$4), 2)

' Dynamic Available Items for POS Export (11_POS_Export!A3)
=LET(
    sz_itm_ids, FILTER('03_Item_Sizes'!A3:A1000, '03_Item_Sizes'!A3:A1000<>""),
    itm_avail, XLOOKUP(sz_itm_ids, '02_Menu_Items'!A3:A500, '02_Menu_Items'!G3:G500, "No"),
    FILTER(sz_itm_ids, itm_avail = '00_Param_Config'!$B$11)
)

' Total Configuration Anomalies (12_Dashboard!F4)
=COUNTIF('02_Menu_Items'!M3#, "❌*")
+ COUNTIF('03_Item_Sizes'!I3#, "❌*")
+ COUNTIF('04_Modifier_Groups'!I3#, "❌*")
+ COUNTIF('08_Group_Assignment'!I3#, "⚠️*")
+ COUNTIF('09_Selection_Rules'!H3#, "❌*")
```

### Validation Rules

| Field / Area | Validation Rule | Error Behavior |
| :--- | :--- | :--- |
| Category & Subcategory IDs | Must be unique and valid | Invalid relationships flagged |
| Active / Availability Flags | Must match configured status baseline (`00_Param_Config`) | Invalid flags affect filtering and health counts |
| Item ID & Item Size | Unique IDs referencing valid parent records | Missing or duplicate records flagged |
| Base Price | Present and within configured warning thresholds | Missing or anomalous prices block `READY_FOR_POS` |
| Modifier Group & Modifier IDs | Unique and linked to active modifier groups | Lookup failures flagged |
| Modifier Pricing Matrix | Complete size and portion pricing records | Incomplete entries require correction |
| Default Modifier Mapping | Valid product/modifier IDs with no duplicate pairs | Invalid or duplicate pairs flagged |
| Assignment Scope (`Category` / `Item`) | Matches valid scope placeholder rules | Invalid scope assignments flagged |
| Selection Limits (Min / Max / Required) | Required groups must have $\text{Min} > 0$; $\text{Max}$ cannot exceed active modifiers | Logical conflicts flagged |
| Order Simulator Inputs | Valid product, size, portion (`Light`/`Normal`/`Extra`/`Xxtra`), and placement (`Whole`/`Left`/`Right`) | Invalid selections trigger warnings |
| POS Export Gate | All product and size-price checks must pass | `HOLD_CHECK_ERROR` replaces `READY_FOR_POS` |

*Scope note:* The validation layer verifies relationships and rules represented inside the workbook; it does not independently confirm whether a specific third-party POS platform supports every custom pricing rule or CSV schema.

### Software Compatibility Note

Because the workbook relies on modern Excel dynamic-array functions (`LET`, `FILTER`, `XLOOKUP`, `UNIQUE`, `COUNTIFS`, `SUMIFS`, and `#` spill references), **Microsoft 365** or **Excel 2021+ / Excel 2024** (desktop or Excel for the Web) is required. Legacy versions (Excel 2016, Excel 2019, and earlier) without dynamic-array support are not compatible.

</details>

---

## Questions, Feedback & Ongoing Product Updates

This product is maintained and improved through practical use and user feedback. If you use the tool, you can ask questions, suggest improvements, report issues, or follow product updates through the links below:

- **Questions & workflow fit:** [Ask a question](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Ideas & improvements:** [Suggest an improvement](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Report a bug or issue:** [Open the Report a bug issue form](https://github.com/HyVoid/restaurant-menu-pricing/issues/new?template=bug-report.yml) under this repository's **Issues** tab *(include your workbook version, Excel version, affected worksheet or workflow step, expected vs. actual result, and reproducible steps)*
- **Product updates & changelog:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)

*Privacy & data handling reminder: Share synthetic or adequately de-identified examples only. Do not publish raw workbooks, POS exports, login credentials, customer orders, payment data, proprietary recipes, supplier contracts, or confidential cost sheets in public GitHub issues or discussions. Use fictional menu items and prices. For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone—test with synthetic data whenever uncertain.*

---

## About Theseus Workshop

**Practical Tools for Clearer Business Decisions.**

Theseus Workshop turns recurring operational and industry logic into editable, unlocked Excel workbooks and operational guides. We build focused spreadsheet systems for teams and independent operators who need traceable calculations in familiar tools.

- **Get this workbook:** [View Restaurant Menu Pricing & POS Staging Toolkit in the Workshop](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template)
- **Explore all nine domains on GitHub:** [Business Decision Toolbox](https://github.com/HyVoid/business-decision-toolbox)
- **Publisher standards and background:** [About Theseus Workshop](https://github.com/HyVoid/HyVoid)

### Companion Tools

If you are managing cafe/restaurant profitability, operational audits, or dynamic pricing guardrails alongside menu configuration, these adjacent tools cover related hospitality workflows:

- **[Flora-Pastry-Coffee-Shop-Operating-Control-System](https://github.com/HyVoid/Flora-Pastry-Coffee-Shop-Operating-Control-System)** — Connects recipe costing, daily sales, inventory consumption, and operating expenses into a unified cafe and foodservice profitability framework.
- **[Caf-audit-tool-for-efficient-reviews](https://github.com/HyVoid/Caf-audit-tool-for-efficient-reviews)** — Converts structured cafe operational observations into a weighted diagnostic score, financial leakage estimate, and prioritized corrective action list.
- **[food-manufacturing-cost-calculator](https://github.com/HyVoid/food-manufacturing-cost-calculator)** — Allocates labor, utilities, overhead, and ingredient costs to each product SKU for unit-level food production economics.
- **[Revenue-Management-Decision-Engine](https://github.com/HyVoid/Revenue-Management-Decision-Engine)** — Governs pricing adjustments through configurable analytical guardrails to prevent unnecessary revenue volatility.

---

## License

The files in this repository are licensed under the **Apache License 2.0**.

See the [LICENSE](LICENSE) file for the complete license terms. You are free to use, modify, and distribute repository materials covered by this license in accordance with its terms. If packaged Excel deliverables downloaded via external store listings specify additional or separate terms, refer to the license documentation included with that package.

---

## Keep Thinking with Theseus Workshop

Every repository in Theseus Workshop documents the logic behind a recurring operational decision. Pick up where it helps most:

1. **Put this method to work:** [View Restaurant Menu Pricing & POS Staging Toolkit in the Workshop](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template) to inspect workbook previews and download the editable Excel workbook.
2. **Read the logic behind the numbers:** [Explore the Journal](https://blog.theseusworkshop.com/) for operational guides on calculation rules, assumptions, and decision trade-offs.
3. **Look through other operational domains:** [Browse the Workshop](https://theseusworkshop.com/) to inspect editable workbooks and free starter sheets across nine domains. Buying is optional.
4. **Follow for the long term:** [Subscribe by email](https://theseusworkshop.com/subscribe) or follow the [RSS feed](https://blog.theseusworkshop.com/feed.xml) for quiet notes on new operational guides, free starter sheets, and domain workbooks.

---

**Theseus Workshop**  
*Stay Curious. Choose Thoughtfully. Deliver Reliably.*

Build the judgment everyday work rarely teaches.  
**Keep thinking with Theseus Workshop.**
