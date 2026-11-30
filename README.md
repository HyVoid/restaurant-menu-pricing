[ 🌐 عربي ](README.ar.md) | [ 🇩🇪 Deutsch ](README.de.md) | [ 🇫🇷 Français ](README.fr.md) | [ 🇳🇱 Nederlands ](README.nl.md) | [ 🇪🇸 Español ](README.sp.md) | [ 🇬🇧 English ](README.md)

# Restaurant Menu Pricing Calculator, Modifier Configuration & POS Staging Toolkit (Excel & Web Template)
<img width="1920" height="1032" alt="image" src="https://github.com/user-attachments/assets/45a7c5cb-ec7e-4744-a38b-e705561fe0d6" />

[![License: Apache 2.0](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)
![Platform](https://img.shields.io/badge/Platform-Web%20App%20%2B%20Excel%20Template-2251FF)
![Tool Type](https://img.shields.io/badge/Tool-Restaurant%20Menu%20Management%20%26%20POS%20Pricing-051C2C)
![Architecture](https://img.shields.io/badge/Architecture-Formula--Driven%20No--VBA-success)

**Stop guessing extra topping prices, leaking profit on custom orders, or breaking your live POS during menu updates.**

This toolkit turns enterprise-grade restaurant menu pricing architecture into a **ready-to-use Excel workbook and free browser sandbox**—built specifically for independent restaurants, pizzerias, cafes, and QSR operators. Manage multi-size menus, calculate half-and-whole pizza topping charges, stop double-charging on included specialty ingredients, validate customer ordering rules, and prepare clean POS import sheets—**with zero coding, zero VBA macros, and no monthly software subscriptions.**

> ### Try the Logic Free in 2 Minutes — Then Own Your Permanent Menu System
>
> - 🌐 **[Launch the Free Interactive Browser Sandbox](https://hyvoid.github.io/restaurant-menu-pricing-template/)** *(No signup required — test a single order's size, half-topping, and included-ingredient pricing live in seconds)*
> - 📥 **[Get the Full Offline Excel Menu Master Toolkit (.xlsx)](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template)** *(Your permanent, reusable menu command center: update ingredient costs once, simulate unlimited orders, catch POS errors automatically before going live — one-time purchase, ongoing updates, 30-day no-questions-asked refund)*

---

## Why "Simple" Restaurant Menu Pricing Quietly Costs You Money (The Industry Reality)

On the surface, pricing a restaurant menu looks straightforward: pick a dish, add an extra topping, ring up the customer.

In practice, the moment your menu includes **sizes, customizable toppings, specialty items, or combo rules**, pricing stops being a simple list—it becomes a **6-way interaction problem**:

1. **Product & Size Tier:** Small, Medium, and Large dishes don't use the same amount of ingredients.
2. **Included Recipe vs. Paid Add-On:** A Hawaiian Pizza already includes ham and pineapple in its base price; a Create-Your-Own pizza does not.
3. **Portion Intensity:** *Light*, *Normal*, *Extra*, and *Double* should not trigger the same charge.
4. **Fractional Placement:** A topping on the *Left Half* or *Right Half* of a pizza uses half the ingredients—but still requires kitchen prep.
5. **Standard vs. Premium Tiers:** Extra mushrooms and extra steak/shrimp have completely different food-cost impacts.
6. **Ordering Guardrails & Tax:** Required choices (crust, cook temp) and maximum topping caps must hold true *before* an order reaches the kitchen.

### The DIY Spreadsheet Trap (Why Knowing the Principle Isn't Enough)

Most restaurant owners *understand* these rules in their head. The trap happens when you try to manage them inside a regular spreadsheet or directly inside your POS backend:

- **When you fix one rule by hand, another quietly breaks.** You raise the price of mozzarella on Pizzas, forget to update it on Calzones and Subs, and bleed margin for months.
- **Specialty items trigger "Double-Charging" or "Free Food" leaks.** Either your POS charges a customer *again* for standard pepperoni already included in a Meat Lover's Pizza (causing checkout complaints and abandoned online orders), or you mark toppings free to stop complaints—and give away double portions at a loss.
- **Half-and-half toppings turn into cashier guesswork.** Without a clear proportional rule, staff either overcharge full-pizza rates (upsetting regulars) or arbitrarily cut prices in half without covering labor.
- **Errors only show up during Friday night rush.** Typing unverified prices straight into Toast, Square, Clover, or Lightspeed means your *customers* become your quality testers.

**You don't need a $3,000 menu consultant or another monthly SaaS bill to run pricing like a major chain.** You just need the right underlying structure—already built, connected, and stress-tested for you.

---

## How Pro-Level Menu Architecture Works (5 Blind Spots This Toolkit Solves Automatically)

*(Written in plain English for owners and managers—no advanced Excel or technical background required.)*

### 1. Fix the "Update Once, Miss Five Places" Leak (Single Source of Truth)
- **The Blind Spot:** When wholesale bacon or cheese jumps 20%, normal spreadsheets force you to hunt down "Extra Bacon" across Burgers, Salads, Sandwiches, and Pizzas. Miss one tab, and your margin disappears.
- **How This Toolkit Solves It:** You enter every ingredient and modifier **once** in a central library. Whether it appears on 3 items or 60 items, updating its price in one cell updates every connected menu item and test order automatically.

### 2. End the "Specialty Item Double-Charge" Trap (Recipe-Aware Conditional Pricing)
- **The Blind Spot:** Flat spreadsheets treat every topping selection as a brand-new purchase. They cannot tell the difference between *"keep the pineapple that comes on a Hawaiian Pizza"* ($0.00 extra) and *"add Extra pineapple"* (paid upgrade).
- **How This Toolkit Solves It:** You tag each specialty dish's built-in ingredients once. The workbook automatically charges **$0.00** for standard included portions and applies the exact size-adjusted upgrade fee only when a customer asks for **Extra** or **Double**.

### 3. Eliminate Half-Pizza & Size Guesswork (Proportional Pricing Rules)
- **The Blind Spot:** Manually calculating Small/Medium/Large × Whole/Left/Right prices across 25 toppings creates hundreds of error-prone rows.
- **How This Toolkit Solves It:** Set one global rule—such as *"Half-pizza topping = 50% or 60% of whole-pizza rate."* The workbook derives every Left-Half, Right-Half, and Whole price automatically across every size.

### 4. Block Impossible Orders Before They Hit the Kitchen (Min/Max Guardrails)
- **The Blind Spot:** Customers skip required options (like crust or side dish) or stack 10 free sauces on an online order because a POS constraint was missed during setup.
- **How This Toolkit Solves It:** Define clear Minimum, Maximum, and Required rules at the modifier-group level. The built-in simulator immediately flags invalid combinations before your menu ever goes live.

### 5. "Crash-Test" Your Menu Before Touching Your Live POS (Pre-POS Validation)
- **The Blind Spot:** Most independent restaurants check menu accuracy *only* by scanning names and base prices—missing unpriced sizes, broken modifier links, or wrong tax totals until live orders fail.
- **How This Toolkit Solves It:** An automated QA dashboard highlights missing prices, broken IDs, and rule conflicts in red, separating clean **`READY_FOR_POS`** rows from items that still need fixing.

### Quick Pain-Point to Solution Map

| Everyday Restaurant Headache | What Happens Without a Structured System | What This Toolkit Does Automatically |
|---|---|---|
| **Scattered Menu Lists & Size Prices** | Prices live across old PDFs, paper notes, and messy POS CSVs. | Organizes categories, dishes, and Small/Med/Large prices in one clean master workbook. |
| **Supplier Price Hikes** | Manually editing dozens of menu rows leads to missed updates and margin leaks. | Change an ingredient price once; every linked dish and combo recalculates instantly. |
| **Specialty Dish Overcharging** | Customers get billed twice for toppings already included in the base recipe. | Separates built-in default ingredients ($0) from paid Extra/Double upgrades automatically. |
| **Half-and-Half Pizza Math** | Cashiers guess left/right topping fees, slowing checkout and hurting trust. | Applies your global fractional rule to compute penny-accurate half and whole charges. |
| **Broken POS Online Orders** | Missing required options or broken modifier caps cause kitchen chaos. | Enforces Min/Max rules and simulates real receipts before POS upload. |
| **Stressful POS Launches** | Incomplete prices go live and trigger register disputes during peak hours. | Flags every missing price or broken link on a visual health dashboard before export. |

---

## See the Difference in Action: Real Order Pricing Example

Imagine a customer orders a **Large Hawaiian Pizza ($18.00)**—which already includes **Ham** and **Pineapple**—and asks for **Extra Pineapple on the Left Half only**.
*(Whole-pizza pineapple add-on = $2.00 | Half-pizza factor = 0.50 | Sales tax = 8%)*

| Pricing Method | What Happens Behind the Scenes | Final Bill | Business Impact |
|---|---|---|---|
| **Typical DIY Sheet / Misconfigured POS** | Fails to recognize Pineapple is already included, OR ignores the "Left Half" placement and charges a full $2.00 (or $4.00) add-on. | **$21.60 – $23.76** | Customer feels overcharged at checkout; trust erodes or online cart is abandoned. |
| **Manual Cashier Guesswork** | Staff waives the charge to avoid doing mental math on "included + extra + left half." | **$19.44** | You silently give away food cost on high-margin upgrades every single shift. |
| **This Menu Pricing Toolkit** | Recognizes Pineapple is included (Normal = $0.00), detects **Extra** upgrade, applies **Left Half** factor (`$2.00 * 0.50 = $1.00`), and adds 8% tax. | **$20.52** | **Exact to the penny.** Fair to the customer, profitable for you, verified before POS upload. |

---

## From Messy Menu to POS-Ready in 4 Simple Steps

No macros to enable. No complex formulas to write. Set up your rules once and reuse the workbook season after season:

1. **Step 1: Set Your Store's Global Rules (2 Minutes)**
   Enter your currency, local sales tax rate, half-topping multiplier (e.g., `0.50` or `0.60`), and premium upcharge settings once on the `Parameters` tab.
2. **Step 2: Paste or Enter Your Menu & Ingredients**
   List your categories, dishes, sizes, and reusable topping/modifier library—or paste directly from an existing POS CSV export.
3. **Step 3: Tag Included Specialty Ingredients & Simulate Real Orders**
   Mark which toppings come standard on specialty items, assign modifier groups, and run real customer scenarios inside the **Order Price Simulator** (testing sizes, left/right halves, extras, and tax).
4. **Step 4: Clear Red Flags & Export Clean POS-Ready Sheets**
   Check the automated **Menu Health Dashboard** to catch any missing prices or broken rules, then export your verified `READY_FOR_POS` table straight into your Toast, Square, Clover, Lightspeed, or custom POS onboarding workflow.

### Preview the Workbook Structure First

Want to inspect the layout, tabs, and clean visual design before downloading? Explore the read-only preview on Google Sheets:

👉 **[View Workbook Preview on Google Sheets](https://docs.google.com/spreadsheets/d/1lgV39qGYJO6mp-5ywQDYXSzAneWu84aM/edit?usp=sharing&ouid=108770714531989318327&rtpof=true&sd=true)**

> **Quick Preview Note:** Because this toolkit uses modern Microsoft Excel dynamic formulas (with zero VBA macros), Google Sheets' preview viewer may display occasional `#NAME?` indicators on certain Excel-native cells. This is strictly a Google Sheets viewer limitation—when you open the downloaded `.xlsx` file in Microsoft Excel, every formula, simulator, and dashboard works cleanly out of the box.

---

## DIY Spreadsheets vs. Free Web Sandbox vs. Full Excel Toolkit

Not sure whether the free browser tool is enough or if you need the full offline Excel workbook? Here is an honest breakdown:

| Capability | Homemade Excel / CSV | Free Browser Sandbox (Included Here) | Full Offline Excel Toolkit (`.xlsx`) |
|---|---|---|---|
| **Best Use Case** | Simple 1-size menus with no modifiers | Quick 2-minute live test of pricing logic | Permanent, reusable menu master & POS prep system |
| **Handles 6-Way Modifier Collisions** *(Size + Tier + Included + Extra + Half + Tax)* | ❌ Prone to silent formula errors | ✅ Single-session demo | ✅ **Full automated engine across your entire menu** |
| **Save & Reuse Your Restaurant's Full Menu** | ⚠️ Manual version chaos | ❌ Does not permanently save store history | ✅ **100% offline permanent master file (.xlsx)** |
| **Update Ingredient Costs Across 50+ Items at Once** | ❌ Manual copy-paste | ❌ Session-only | ✅ **One-cell update recalculates everything** |
| **Automated POS Error & Readiness Dashboard** | ❌ Errors found during live service | ⚠️ Basic test view | ✅ **Full QA audit & `READY_FOR_POS` export tab** |
| **Multi-Season / Multi-Store Reusability** | ❌ Start over or risk breaking links | ❌ Not designed for archive | ✅ **Duplicate cleanly for seasonal menus or new locations** |
| **Cost & Risk** | Hours of trial-and-error + hidden margin leaks | **Free** | **Small one-time purchase · Ongoing updates · 30-day refund guarantee** |

> **Ready to stop wrestling with fragile menu spreadsheets and run your pricing like a seasoned pro?**
>
> - 🌐 **[Test Your First Menu Rule in the Free Web Sandbox](https://hyvoid.github.io/restaurant-menu-pricing-template/)**
> - 📥 **[Download the Complete Offline Excel Toolkit (.xlsx) — Instant Access](https://theseusworkshop.com/l/dznbyd?utm_source=github&utm_medium=GitHub%20README&utm_campaign=readme%20new%20launch&utm_content=restaurant-menu-pricing-template)**

---

## Who This Toolkit Is Built For (And Who It's Not For)

Designed for practical hospitality operators who want **professional-grade operational control without enterprise software costs**:

- **Independent Pizzeria & Restaurant Owners** (`Pizza Menu Pricing Calculator & Topping Spreadsheet`)
  Finally lock down exact half-pizza, whole-pizza, size-upgrade, and specialty-item pricing—so you protect margins and walk into every price update feeling confident and organized.
- **QSR, Cafe & Fast-Casual Operators** (`Multi-Size Restaurant Menu Management Template`)
  Keep complex build-your-own bowls, burgers, sandwiches, and combo add-ons clean and consistent across seasons or multiple units in one zero-bloat Excel file.
- **POS Onboarding & Menu Administrators** (`Restaurant POS Menu Staging & Import Checklist`)
  Stage, clean, and verify raw menu data before touching Toast, Square, Clover, Lightspeed, or custom POS databases—catching missing prices and broken Min/Max rules before launch day.
- **Hospitality Consultants & Menu Engineers** (`Menu Engineering & Modifier Architecture Toolkit`)
  Hand clients an audit-ready, transparent menu pricing workbook instead of messy static lists, and demonstrate exact checkout totals live during client reviews.

**Who this toolkit is NOT designed for:**
If you need a live point-of-sale register, credit card payment processor, kitchen display system (KDS), live raw-inventory depletion tracker, or FDA nutrition label generator, you need a dedicated POS/ERP software platform. This toolkit is your **pre-POS menu pricing command center, order simulator, and quality-assurance layer**—built so that whatever POS you use runs with clean, profitable, error-free menu data.

---

## Technical Details & Workbook Architecture

<details>
<summary>For Excel practitioners, technical reviewers, and developers — expand to inspect the 13-sheet architecture, data flow, formulas, and validation rules.</summary>

### Workbook Architecture

The toolkit is designed as a relational menu configuration database and pricing-validation engine rather than a collection of independent menu spreadsheets.

Its architecture follows three principles:

1. **Single Source of Truth:** Each category, product, size, modifier, and pricing rule has a designated master-data location.
2. **Reusable Relationships:** Menu items inherit modifier groups through category-level or item-level assignments instead of duplicating configuration records.
3. **Automated Validation and Output:** Dynamic formulas connect the master data, calculate customer prices, detect configuration errors, and generate standardized POS export records.

The workbook contains five functional modules and 13 worksheets.

#### 1. Global Parameters & Pricing Rules

| Worksheet | Responsibility |
|---|---|
| `00_Param_Config` | Centralizes currency, tax rate, whole/half pricing factors, premium modifier surcharges, operational thresholds, status indicators, and conditional pricing rules. |

This worksheet is the global control layer. Pricing assumptions and business status identifiers are maintained centrally instead of being embedded as fixed values in individual calculation formulas.

#### 2. Menu Product Master Data

| Worksheet | Responsibility |
|---|---|
| `01_Menu_Categories` | Maintains menu categories, subcategories, display order, and category availability. |
| `02_Menu_Items` | Stores individual product identities, descriptions, category relationships, product types, and availability. |
| `03_Item_Sizes` | Stores size-specific product prices and connects each size to its parent menu item. |

The separation between product identity and size-specific pricing prevents the product master from expanding horizontally every time a new size or pricing option is introduced.

#### 3. Reusable Modifiers & Multi-Dimensional Pricing

| Worksheet | Responsibility |
|---|---|
| `04_Modifier_Groups` | Defines customer-facing modifier groups and their operational scope. |
| `05_Modifiers` | Maintains globally reusable ingredients and modifier identities. |
| `06_Modifier_Pricing` | Stores modifier prices by product size and portion level, with whole/left/right placement calculations. |

The same ingredient can be reused across multiple products without creating separate copies of its master record.

#### 4. Relationship Mapping & Selection Constraints

| Worksheet | Responsibility |
|---|---|
| `07_Default_Modifiers` | Maps specialty products to their included ingredients and default quantities. |
| `08_Group_Assignment` | Assigns modifier groups at either category level or individual product level. |
| `09_Selection_Rules` | Controls minimum selections, maximum selections, required groups, and multiple-selection permissions. |

This module determines which modifier groups apply to each product and whether the resulting customer selection configuration is logically valid.

#### 5. Order Simulation, POS Export & Monitoring

| Worksheet | Responsibility |
|---|---|
| `10_Order_Test` | Simulates customer selections and calculates final prices while checking selection-rule compliance. |
| `11_POS_Export` | Generates a standardized list of available products, sizes, prices, modifier summaries, and synchronization status. |
| `12_Dashboard` | Summarizes menu health, configuration anomalies, product availability, and POS readiness. |

#### Data Flow

The complete data flow follows this sequence:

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
03_Item_Sizes                           |
       |                                |
       +---------------+----------------+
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
       Price QA    POS Update    Configuration
                                  Monitoring
```

### Decision Framework

The toolkit is built around four operational decisions.

| Decision | Information Required | Decision Outcome |
| --- | --- | --- |
| What can be sold? | Category, product, size, and availability records. | Identifies the valid menu structure and available product configurations. |
| What should customers pay? | Base price, modifier pricing, included ingredients, portion quantities, placement, and tax. | Determines the calculated customer price for a specific order configuration. |
| What can customers select? | Modifier assignments, group membership, required status, and minimum/maximum selection limits. | Identifies valid and invalid ordering configurations. |
| Is the menu ready for POS synchronization? | Master-data integrity, pricing completeness, modifier relationships, and validation status. | Separates records ready for export from records requiring correction. |

The framework distinguishes three different types of information:

- **Product facts:** What the restaurant sells and which sizes are available.
- **Commercial rules:** How ingredients, quantities, and placement affect the selling price.
- **Operational constraints:** Which selections are permitted and whether the configuration is ready for deployment.

This separation prevents a product description, a pricing assumption, and an ordering restriction from being treated as interchangeable data.

### Three Common Pricing & Configuration Traps (Technical View)

#### Trap 1 — Charging Twice for Ingredients Already Included

The decision: Set a specialty pizza's customer price based on its listed ingredients.

The unnoticed flaw: A conventional modifier calculation adds the standard topping price regardless of whether that topping is already included in the specialty product.

Consider a Hawaiian Pizza with ham and pineapple included in its base price.

| Customer Selection | Incorrect Treatment | Correct Treatment |
| --- | --- | --- |
| Normal ham | Adds a topping charge | No additional charge |
| Light pineapple | Adds a topping charge | No additional charge |
| Extra ham | Adds a topping charge without considering inclusion | Applies the configured extra-quantity pricing rule |
| Extra pineapple | Uses the standard modifier price without checking inclusion | Applies the configured extra-quantity pricing rule |

The `07_Default_Modifiers` mapping identifies included ingredients. The conditional pricing rules then determine the applicable multiplier based on inclusion status and selected portion type.

#### Trap 2 — Treating Half-Pizza Toppings as Independent Fixed Prices

The decision: Charge the same modifier price regardless of whether a topping covers the entire pizza or only one half.

For example, assume a whole-pizza topping costs $2.00.

| Placement | Incorrect Price | Correct Price |
| --- | --- | --- |
| Whole | $2.00 | $2.00 |
| Left | $2.00 | $1.00 |
| Right | $2.00 | $1.00 |

The corrected approach derives left- and right-half prices from the whole-price reference using centralized pricing factors.

#### Trap 3 — Treating POS Menu Readiness as a Data Entry Task

The decision: Send the latest menu spreadsheet to the POS provider after updating product prices.

A product may have a base price but still contain a missing size record, an invalid category relationship, an unavailable modifier group, missing default ingredient mappings, or inconsistent minimum and maximum selection rules.

| Review Approach | Risk | Corrected Approach |
| --- | --- | --- |
| Check whether the product name exists. | Incomplete products appear ready. | Validate product identity and category relationships. |
| Check whether a base price exists. | Some available sizes remain unpriced. | Validate each configured product-size combination. |
| Check whether modifier groups are listed. | Invalid or empty groups may reach the POS. | Validate group membership and selection constraints. |
| Export the entire menu. | Errors are transferred to the POS configuration. | Export eligible records and review synchronization status. |

### Worked Calculation Walkthrough

Scenario: Testing a Large Hawaiian Pizza with Extra Pineapple on the Left Half.

| Input | Value |
| --- | --- |
| Product | Hawaiian Pizza |
| Size | Large |
| Base Price | $18.00 |
| Included Ingredients | Ham, Pineapple |
| Selected Modifier | Pineapple |
| Selected Quantity | Extra |
| Placement | Left |
| Whole Modifier Price | $2.00 |
| Left Half Factor | 0.50 |
| Sales Tax | 8.00% |

```text
Step 1: Identify included status -> Pineapple = Included
Step 2: Look up multiplier for (Included + Extra) -> 1.00
Step 3: Apply placement factor -> $2.00 * 0.50 = $1.00
Step 4: Additional Charge -> $1.00 * 1.00 = $1.00
Step 5: Pre-Tax Total -> $18.00 + $1.00 = $19.00
Step 6: Final Customer Price (8% tax) -> $19.00 * 1.08 = $20.52
```

Actual results depend on your restaurant's own pricing matrix, modifier prices, and tax settings.

### Formula Reference

The workbook uses native Excel dynamic-array functions to maintain relationships between menu records, calculate prices, and generate validation outputs.

Core functions include:

| Function | Purpose |
|---|---|
| `LET` | Names intermediate calculations and keeps complex formulas readable. |
| `FILTER` | Extracts valid records and dynamically generates output lists. |
| `XLOOKUP` | Retrieves related product, category, modifier, and pricing information. |
| `COUNTIF` / `COUNTIFS` | Counts records and checks selection or configuration conditions. |
| `UNIQUE` | Generates distinct category and product identifiers. |
| `SUM` / `SUMIFS` | Aggregates modifier charges and business values. |
| `IF` / `AND` / `OR` | Applies pricing conditions and validation rules. |
| `ROUND` | Controls monetary calculation precision. |
| `AVERAGEIFS` | Calculates category-level average starting prices. |

#### 1. Global Parameters — `00_Param_Config`

**Static configuration parameters**

| Parameter | Reference | Purpose |
|---|---|---|
| Currency Symbol | `B3` | Controls monetary presentation. |
| Sales Tax Rate | `B4` | Calculates final customer prices. |
| Left Half Factor | `B5` | Calculates left-half modifier prices. |
| Right Half Factor | `B6` | Calculates right-half modifier prices. |
| Whole Factor | `B7` | Controls whole-portion pricing. |
| Premium Modifier Surcharge | `B8` | Provides the configured premium pricing adjustment. |
| Modifier Group Warning Threshold | `B9` | Flags excessive modifier-group assignments. |
| High Price Warning Threshold | `B10` | Identifies unusually high product prices. |
| POS Export Availability Baseline | `B11` | Defines the status used for POS export filtering. |
| Default Active Status | `B12` | Centralizes the active-status identifier. |
| Included Status | `B13` | Identifies default included ingredients. |
| Standard Modifier Tier | `B14` | Identifies the standard modifier tier. |

**Conditional pricing matrix**

The `E3:J10` area maintains the conditional pricing rules, combining Included Status Condition, Selection Type Condition, and Pricing Multiplier Result via a composite lookup key.

#### 2. Menu Master Data — `01_Menu_Categories`, `02_Menu_Items`, `03_Item_Sizes`

**Category hierarchy** (`01_Menu_Categories!H3`):

```excel
=LET(
    cat_name, FILTER(B3:B100, E3:E100<>""),
    sub_name, FILTER(F3:F100, E3:E100<>""),
    cat_name & " > " & sub_name
)
```

**Active product count by subcategory** (`01_Menu_Categories!I3`):

```excel
=LET(
    sub_ids, FILTER(E3:E100, E3:E100<>""),
    COUNTIFS(
        '02_Menu_Items'!D3:D500, sub_ids,
        '02_Menu_Items'!G3:G500, '00_Param_Config'!$B$12
    )
)
```

**Category configuration status** (`01_Menu_Categories!J3`):

```excel
=LET(
    cat_active, FILTER(D3:D100, E3:E100<>""),
    item_cnt, I3#,
    IF(cat_active <> '00_Param_Config'!$B$12, "⏸️ 已停用",
        IF(item_cnt = 0, "⚠️ 空分类预警", "✅ 正常")
    )
)
```

**Product-size composite key** (`03_Item_Sizes`):

```excel
=Item_ID & "|" & Size_ID
```

#### 3. Modifier Master Data & Pricing — `04_Modifier_Groups`, `05_Modifiers`, `06_Modifier_Pricing`

**Active modifier count** (`04_Modifier_Groups!F3`):

```excel
=LET(
    grp_ids, FILTER(A3:A100, A3:A100<>""),
    COUNTIFS(
        '05_Modifiers'!B3:B500, grp_ids,
        '05_Modifiers'!E3:E500, '00_Param_Config'!$B$12
    )
)
```

**Modifier group selection-rule lookup** (`04_Modifier_Groups!G3`):

```excel
=LET(
    grp_ids, FILTER(A3:A100, A3:A100<>""),
    XLOOKUP(
        grp_ids,
        '09_Selection_Rules'!A3:A100,
        '09_Selection_Rules'!B3:B100,
        -1
    )
)
```

`06_Modifier_Pricing` maintains pricing by `Modifier ID + Size ID + Selection Type`, deriving Whole, Left, and Right prices from centralized pricing factors.

#### 4. Default Ingredients & Relationship Mapping — `07_Default_Modifiers`, `08_Group_Assignment`, `09_Selection_Rules`

**Default modifier lookup key** (`07_Default_Modifiers!E3`):

```excel
=LET(
    itm_ids, FILTER(A3:A1000, A3:A1000<>""),
    mod_ids, FILTER(B3:B1000, A3:A1000<>""),
    itm_ids & "|" & mod_ids
)
```

**Product name reference** (`07_Default_Modifiers!F3`):

```excel
=LET(
    itm_ids, FILTER(A3:A1000, A3:A1000<>""),
    XLOOKUP(
        itm_ids,
        '02_Menu_Items'!A3:A500,
        '02_Menu_Items'!B3:B500,
        "❌ 商品ID无效"
    )
)
```

**Modifier name reference** (`07_Default_Modifiers!G3`):

```excel
=LET(
    mod_ids, FILTER(B3:B1000, A3:A1000<>""),
    XLOOKUP(
        mod_ids,
        '05_Modifiers'!A3:A500,
        '05_Modifiers'!C3:C500,
        "❌ 配料ID无效"
    )
)
```

`08_Group_Assignment` supports both `Category`-level and `Item`-level assignments, while `09_Selection_Rules` governs Min, Max, Required, and Multi-Select constraints.

#### 5. Customer Price Simulation — `10_Order_Test`

- **Selected product name (`E3`):** `=XLOOKUP(B3, '02_Menu_Items'!A3:A500, '02_Menu_Items'!B3:B500 & " (" & '02_Menu_Items'!F3:F500 & ")", "⚠️ 请选择有效商品ID")`
- **Base size price (`E4`):** `=XLOOKUP(B3 & "|" & B4, '03_Item_Sizes'!F3#, '03_Item_Sizes'!D3:D1000, 0)`
- **Total modifier upcharge (`E5`):** `=SUM(J10#)`
- **Pre-tax customer price (`E6`):** `=E4+E5`
- **Final customer price including tax (`E7`):** `=ROUND(E6 * (1 + '00_Param_Config'!$B$4), 2)`

#### 6. POS Export — `11_POS_Export`

Dynamically filters available products (`A3`) and outputs product names (`B3`), size names (`D3`), base prices (`E3`), modifier summaries, and POS readiness status (`READY_FOR_POS` vs. `HOLD_CHECK_ERROR`).

```excel
=LET(
    sz_itm_ids,
    FILTER(
        '03_Item_Sizes'!A3:A1000,
        '03_Item_Sizes'!A3:A1000<>""
    ),
    itm_avail,
    XLOOKUP(
        sz_itm_ids,
        '02_Menu_Items'!A3:A500,
        '02_Menu_Items'!G3:G500,
        "No"
    ),
    FILTER(
        sz_itm_ids,
        itm_avail = '00_Param_Config'!$B$11
    )
)
```

#### 7. Dashboard & Configuration Monitoring — `12_Dashboard`

Tracks six operational KPIs: Total Active Categories, Total Available Items (`C4`), Total Reusable Modifiers, Total Pricing Rules Count, Total Config Anomalies (`F4`), and POS Ready Item Count (`G4`).

```excel
=COUNTIF('02_Menu_Items'!M3#, "❌*")
+ COUNTIF('03_Item_Sizes'!I3#, "❌*")
+ COUNTIF('04_Modifier_Groups'!I3#, "❌*")
+ COUNTIF('08_Group_Assignment'!I3#, "⚠️*")
+ COUNTIF('09_Selection_Rules'!H3#, "❌*")
```

### Validation Rules

| Field / Area | Validation Rule | Error Behavior |
| --- | --- | --- |
| Category & Subcategory IDs | Must be unique and valid. | Invalid relationships are flagged. |
| Active / Availability Flags | Must match configured Yes/No status baseline. | Invalid status affects filtering and health checks. |
| Item ID & Item Size | Must be unique and reference valid parent records. | Missing or duplicate records are flagged. |
| Base Price | Must be present and within configured warning thresholds. | Missing or anomalous prices block POS readiness. |
| Modifier Group & Modifier IDs | Must be unique and linked to active groups. | Lookup errors are flagged. |
| Modifier Pricing Matrix | Must include required size and portion pricing records. | Incomplete matrices require correction. |
| Default Modifier Mapping | Product/modifier IDs must exist with no duplicate pairs. | Invalid or duplicate mappings are flagged. |
| Assignment Scope (`Category` / `Item`) | Must match valid scope placeholder rules. | Invalid scope assignments are flagged. |
| Selection Limits (Min / Max / Required) | Required groups must have Min > 0; Max cannot exceed active modifiers. | Logical conflicts are flagged. |
| Order Simulator Inputs | Must use valid product, size, portion (`Light`/`Normal`/`Extra`/`Xxtra`), and placement (`Whole`/`Left`/`Right`). | Invalid selections trigger warnings. |
| POS Export Gate | All product and size-price checks must pass. | `HOLD_CHECK_ERROR` replaces `READY_FOR_POS`. |

Important operational distinction: The validation layer checks the configured relationships and business rules represented in the workbook. It does not independently verify whether a specific POS provider accepts every exported field or supports every pricing behavior.

</details>

---

## About Theseus Workshop — Pro-Level Workflows, Built for Everyday Operators

Most small business owners and independent operators don't struggle because they lack work ethic—they struggle because enterprise-level operational methods are usually locked behind expensive consultants or bloated monthly software.

**[Theseus Workshop](https://theseusworkshop.com)** was built with one simple mission: **turn professional industry cognition into affordable, ready-to-use Excel tools that anyone can run on day one.**

- **Built for real decisions, not textbook theory:** Every workbook encodes the cross-factor edge cases that usually trip up DIY spreadsheets.
- **Continuously maintained & refined:** As our core tools grow with real operator feedback, we keep fixing edge-case bugs and polishing workflows to earn your long-term trust.
- **One practical ecosystem across your business:** Beyond restaurant & hospitality menu engineering, Theseus Workshop builds ready-to-use Excel decision toolkits for **Cash Flow Management, Supply Chain & Inventory, Lean Production, Construction, and Compliance**—helping lean teams solve big operational headaches for a fraction of the cost.

👉 **[Explore All Business Decision Toolkits at Theseus Workshop](https://theseusworkshop.com)**

---

## Questions, Feedback & Product Updates

We actively improve this toolkit based on real-world restaurant workflows, edge cases, and operator feedback:

- **Questions & usage help:** [Open a discussion](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/questions)
- **Workflow ideas & feature requests:** [Share an idea](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/ideas)
- **Ongoing product updates & fixes:** [Follow product updates](https://github.com/HyVoid/business-decision-toolbox/discussions/categories/product-updates)
- **Report a bug:** Use the **Report a bug** issue form in this repository (include the workbook version, affected tab/workflow, expected vs. actual result, and reproducible steps).

## Privacy & Data Handling Notice

Please use synthetic or de-identified examples when reporting issues. Do not publish raw workbooks, POS exports, login details, customer orders, payment data, proprietary recipes, supplier contracts, or confidential cost sheets in public GitHub issues or discussions. Use fictional menu items and prices.

For browser-based tools, do not infer data storage, transmission, or retention behavior from the user interface alone. When uncertain, test with synthetic data only.

## License

This project is licensed under the Apache License 2.0. See the [LICENSE](LICENSE) file for the complete license terms.
