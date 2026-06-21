"""
AG9 Restaurant Intelligence — Data Layer
=========================================
Pure-pandas ingestion, validation, and analytics logic.

Deliberately has ZERO dependency on Streamlit or Plotly so that every function
here can be unit-tested with plain pandas, independent of the UI layer.
`dashboard.py` imports this module and only adds presentation on top.

Design notes
------------
- Every public function is defensive: missing columns, empty sheets, and
  all-NaN numeric columns degrade to safe defaults (0 / empty DataFrame)
  instead of raising.
- `parse_workbook` never raises for a malformed *sheet*; it raises only if
  the file itself cannot be opened at all (caller should catch and show a
  friendly error).
"""

from __future__ import annotations

import io
from typing import Optional

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# 1. SCHEMA DEFINITION (the "Star Schema" contract)
# ----------------------------------------------------------------------------
REQUIRED_SHEETS: dict[str, list[str]] = {
    "Dim_Menu_Master": ["Menu_ID", "Menu_Name", "Department", "Category", "Selling_Price"],
    "Dim_Inventory": ["Item_ID", "Item_Name", "Inventory_Department", "Unit_Of_Measure", "Reorder_Level"],
    "Dim_Staff": ["Staff_ID", "Staff_Name", "Position", "Department", "Base_Salary"],
    "Dim_Recipe_BOM": ["Menu_Code", "Menu_Name", "RM_ID", "RM_Name", "Usage_Qty", "Unit", "Type", "Unit_Cost", "Sub_Cost"],
    "Fact_Sales": ["Sale_ID", "Date", "Menu_ID", "Staff_ID", "Menu_Code", "Menu_Name", "SubCategory_Name",
                   "Quantity_Sold", "Gross_Amount", "Foc", "Discount_Amount", "Net_Amount", "Income_Type"],
    "Fact_Purchase": ["Purchase_ID", "Date", "Item_ID", "Department", "Quantity_Purchased", "Unit_Cost", "Total_Cost"],
    "Fact_Expense": ["Expense_ID", "Date", "Department", "Expense_Category", "Expense_Component", "Amount"],
    "Fact_Inventory": ["Inventory_Log_ID", "Date", "Item_ID", "Department_Name", "Beginning_Qty", "Received_Qty",
                        "Wastage_Qty", "Ending_Qty", "Unit_Cost_Snapshot", "Inventory_Value"],
    "Fact_DailySales_Target": ["Target_ID", "Date", "Department", "Daily_Target_Amount"],
    "Dim_Date": ["Date", "Year", "Month", "Month_Name", "Quarter", "Day_Of_Week"],
}

DATE_COLUMNS = {
    "Fact_Sales": ["Date"], "Fact_Purchase": ["Date"], "Fact_Expense": ["Date"],
    "Fact_Inventory": ["Date"], "Fact_DailySales_Target": ["Date"], "Dim_Date": ["Date"],
}

NUMERIC_COLUMNS = {
    "Dim_Menu_Master": ["Selling_Price"],
    "Dim_Staff": ["Base_Salary"],
    "Dim_Recipe_BOM": ["Usage_Qty", "Unit_Cost", "Sub_Cost"],
    "Fact_Sales": ["Quantity_Sold", "Gross_Amount", "Foc", "Discount_Amount", "Net_Amount"],
    "Fact_Purchase": ["Quantity_Purchased", "Unit_Cost", "Total_Cost"],
    "Fact_Expense": ["Amount"],
    "Fact_Inventory": ["Beginning_Qty", "Received_Qty", "Wastage_Qty", "Ending_Qty",
                        "Unit_Cost_Snapshot", "Inventory_Value"],
    "Fact_DailySales_Target": ["Daily_Target_Amount"],
}

# Columns, by sheet, that can hold a "department-like" dimension. Used to build
# the unified department filter and to apply it across heterogeneous sheets.
DEPARTMENT_COLUMNS = {
    "Dim_Menu_Master": "Department",
    "Dim_Staff": "Department",
    "Dim_Inventory": "Inventory_Department",
    "Fact_Purchase": "Department",
    "Fact_Expense": "Department",
    "Fact_Inventory": "Department_Name",
    "Fact_DailySales_Target": "Department",
}


def _empty(sheet_name: str) -> pd.DataFrame:
    return pd.DataFrame(columns=REQUIRED_SHEETS[sheet_name])


def _coerce_types(sheets: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    """Coerce date/numeric columns in place (defensively) and return the dict."""
    for name, df in sheets.items():
        if df is None:
            continue
        for col in DATE_COLUMNS.get(name, []):
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors="coerce")
        for col in NUMERIC_COLUMNS.get(name, []):
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
        sheets[name] = df
    return sheets


def parse_workbook(file_bytes: bytes, filename: str) -> dict:
    """
    Parse an uploaded .xlsx / .csv into the standard model.
    """
    return _process_workbook(pd.ExcelFile(io.BytesIO(file_bytes)) if not filename.lower().endswith(".csv") else None, 
                             pd.read_csv(io.BytesIO(file_bytes)) if filename.lower().endswith(".csv") else None)

def parse_google_sheet(sheet_url: str) -> dict:
    """
    Fetch and parse a Google Sheet URL into the standard model.
    Converts /edit?usp=sharing into /export?format=xlsx
    """
    import requests
    try:
        if "/edit" in sheet_url:
            export_url = sheet_url.split("/edit")[0] + "/export?format=xlsx"
        else:
            export_url = sheet_url
        
        response = requests.get(export_url)
        response.raise_for_status()
        return _process_workbook(pd.ExcelFile(io.BytesIO(response.content)), None)
    except Exception as e:
        raise Exception(f"Failed to fetch Google Sheet: {e}")

def _process_workbook(xls: Optional[pd.ExcelFile], csv_df: Optional[pd.DataFrame]) -> dict:
    tables: dict[str, pd.DataFrame] = {}
    extra: dict[str, pd.DataFrame] = {}
    health: dict[str, str] = {}

    if csv_df is not None:
        matched = None
        for name, cols in REQUIRED_SHEETS.items():
            if set(cols).issubset(set(csv_df.columns)):
                matched = name
                break
        if matched:
            tables[matched] = csv_df
            health[matched] = "ok" if not csv_df.empty else "empty"
        else:
            extra["Uploaded_CSV"] = csv_df
    elif xls is not None:
        for sheet_name in xls.sheet_names:
            try:
                df = xls.parse(sheet_name)
            except Exception:
                df = pd.DataFrame()

            if sheet_name in REQUIRED_SHEETS:
                if df is None or df.empty:
                    health[sheet_name] = "empty"
                    df = _empty(sheet_name)
                else:
                    for col in REQUIRED_SHEETS[sheet_name]:
                        if col not in df.columns:
                            df[col] = np.nan
                    health[sheet_name] = "ok"
                tables[sheet_name] = df
            else:
                extra[sheet_name] = df

    for name in REQUIRED_SHEETS:
        if name not in tables:
            tables[name] = _empty(name)
            health[name] = "missing"

    tables = _coerce_types(tables)
    return {"tables": tables, "extra": extra, "health": health}


def empty_model() -> dict:
    """Used as a safe fallback if a workbook fails to open at all."""
    tables = {name: _coerce_types({name: _empty(name)})[name] for name in REQUIRED_SHEETS}
    health = {name: "missing" for name in REQUIRED_SHEETS}
    return {"tables": tables, "extra": {}, "health": health}


# ----------------------------------------------------------------------------
# 2. SEMANTIC MODEL — join facts to dims ONCE, so every chart reuses the
#    same enriched, analysis-ready frames instead of re-joining repeatedly.
# ----------------------------------------------------------------------------
def build_semantic_model(tables: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    menu_master = tables.get("Dim_Menu_Master", _empty("Dim_Menu_Master")).copy()
    recipe_bom = tables.get("Dim_Recipe_BOM", _empty("Dim_Recipe_BOM")).copy()
    staff = tables.get("Dim_Staff", _empty("Dim_Staff")).copy()
    inventory_dim = tables.get("Dim_Inventory", _empty("Dim_Inventory")).copy()

    sales = tables.get("Fact_Sales", _empty("Fact_Sales")).copy()
    purchase = tables.get("Fact_Purchase", _empty("Fact_Purchase")).copy()
    expense = tables.get("Fact_Expense", _empty("Fact_Expense")).copy()
    inventory = tables.get("Fact_Inventory", _empty("Fact_Inventory")).copy()
    target = tables.get("Fact_DailySales_Target", _empty("Fact_DailySales_Target")).copy()

    # --- Theoretical unit cost per menu item ---------------------------------
    # NOTE on financial logic: the BOM's `Unit_Cost` is the cost of one unit of
    # a *raw material*, not of a finished menu item — multiplying it directly
    # by Quantity_Sold (as a literal reading might suggest) would silently
    # ignore recipe quantities (Usage_Qty) and understate/overstate COGS.
    # `Sub_Cost` (= Usage_Qty * Unit_Cost) already represents one ingredient's
    # contribution to one serving, so the correct theoretical plate cost is
    # SUM(Sub_Cost) across every BOM row for that Menu_Code. This is what
    # actually gets multiplied by Quantity_Sold below — the financially
    # correct implementation of the "Theoretical COGS" requirement.
    if not recipe_bom.empty and "Menu_Code" in recipe_bom.columns:
        menu_unit_cost = (
            recipe_bom.groupby("Menu_Code", as_index=False)["Sub_Cost"]
            .sum()
            .rename(columns={"Sub_Cost": "Theoretical_Unit_Cost"})
        )
    else:
        menu_unit_cost = pd.DataFrame(columns=["Menu_Code", "Theoretical_Unit_Cost"])

    # --- Enrich Fact_Sales: bring in Department/Category + theoretical cost --
    if not sales.empty:
        if not menu_master.empty and "Menu_ID" in menu_master.columns:
            sales = sales.merge(
                menu_master[["Menu_ID", "Department", "Category"]],
                on="Menu_ID", how="left", suffixes=("", "_menu"),
            )
        else:
            sales["Department"] = np.nan
            sales["Category"] = np.nan

        sales = sales.merge(menu_unit_cost, on="Menu_Code", how="left")
        sales["Theoretical_Unit_Cost"] = sales["Theoretical_Unit_Cost"].fillna(0.0)
        sales["Quantity_Sold"] = pd.to_numeric(sales.get("Quantity_Sold", 0), errors="coerce").fillna(0.0)
        sales["Net_Amount"] = pd.to_numeric(sales.get("Net_Amount", 0), errors="coerce").fillna(0.0)
        sales["Gross_Amount"] = pd.to_numeric(sales.get("Gross_Amount", 0), errors="coerce").fillna(0.0)
        sales["Theoretical_COGS"] = sales["Quantity_Sold"] * sales["Theoretical_Unit_Cost"]
        sales["Department"] = sales["Department"].fillna("Unassigned")
        sales["SubCategory_Name"] = sales.get("SubCategory_Name", pd.Series(dtype=object)).fillna("Unspecified")
    else:
        for col in ["Department", "Category", "Theoretical_Unit_Cost", "Theoretical_COGS"]:
            sales[col] = pd.Series(dtype="float64" if col in ("Theoretical_Unit_Cost", "Theoretical_COGS") else "object")

    # --- Inventory: defensive recompute of Inventory_Value / Wastage_Value ---
    if not inventory.empty:
        inventory["Ending_Qty"] = pd.to_numeric(inventory.get("Ending_Qty", 0), errors="coerce").fillna(0.0)
        inventory["Wastage_Qty"] = pd.to_numeric(inventory.get("Wastage_Qty", 0), errors="coerce").fillna(0.0)
        inventory["Unit_Cost_Snapshot"] = pd.to_numeric(inventory.get("Unit_Cost_Snapshot", 0), errors="coerce").fillna(0.0)
        computed_value = inventory["Ending_Qty"] * inventory["Unit_Cost_Snapshot"]
        existing_value = pd.to_numeric(inventory.get("Inventory_Value", np.nan), errors="coerce")
        inventory["Inventory_Value"] = existing_value.fillna(computed_value)
        inventory["Wastage_Value"] = inventory["Wastage_Qty"] * inventory["Unit_Cost_Snapshot"]
        inventory["Department_Name"] = inventory.get("Department_Name", pd.Series(dtype=object)).fillna("Unassigned")
    else:
        inventory["Wastage_Value"] = pd.Series(dtype="float64")

    if not purchase.empty:
        purchase["Department"] = purchase.get("Department", pd.Series(dtype=object)).fillna("Unassigned")
        purchase["Total_Cost"] = pd.to_numeric(purchase.get("Total_Cost", 0), errors="coerce").fillna(0.0)

    if not expense.empty:
        expense["Department"] = expense.get("Department", pd.Series(dtype=object)).fillna("Unassigned")
        expense["Amount"] = pd.to_numeric(expense.get("Amount", 0), errors="coerce").fillna(0.0)

    if not target.empty:
        target["Department"] = target.get("Department", pd.Series(dtype=object)).fillna("Unassigned")
        target["Daily_Target_Amount"] = pd.to_numeric(target.get("Daily_Target_Amount", 0), errors="coerce").fillna(0.0)

    return {
        "sales": sales, "purchase": purchase, "expense": expense, "inventory": inventory,
        "target": target, "menu_master": menu_master, "recipe_bom": recipe_bom,
        "staff": staff, "inventory_dim": inventory_dim,
    }


# ----------------------------------------------------------------------------
# 3. GLOBAL FILTERS
# ----------------------------------------------------------------------------
def get_filter_options(semantic: dict[str, pd.DataFrame]) -> dict:
    dates = []
    for key, col in [("sales", "Date"), ("purchase", "Date"), ("expense", "Date"),
                      ("inventory", "Date"), ("target", "Date")]:
        df = semantic.get(key)
        if df is not None and not df.empty and col in df.columns:
            valid = df[col].dropna()
            if not valid.empty:
                dates.append(valid)

    if dates:
        all_dates = pd.concat(dates)
        date_min, date_max = all_dates.min().date(), all_dates.max().date()
    else:
        today = pd.Timestamp.today().date()
        date_min, date_max = today, today

    departments = set()
    for df, col in [
        (semantic.get("menu_master"), "Department"), (semantic.get("staff"), "Department"),
        (semantic.get("purchase"), "Department"), (semantic.get("expense"), "Department"),
        (semantic.get("inventory"), "Department_Name"), (semantic.get("target"), "Department"),
        (semantic.get("sales"), "Department"),
    ]:
        if df is not None and not df.empty and col in df.columns:
            departments.update(df[col].dropna().unique().tolist())
    departments = sorted(d for d in departments if str(d).strip() and str(d).lower() != "unassigned") + \
                  (["Unassigned"] if "Unassigned" in departments else [])

    subcats = []
    sales = semantic.get("sales")
    if sales is not None and not sales.empty and "SubCategory_Name" in sales.columns:
        subcats = sorted(sales["SubCategory_Name"].dropna().unique().tolist())

    # Extract year and month options for the new filters
    years = sorted(list(set(d.year for d in all_dates))) if dates else [pd.Timestamp.today().year]
    months = ["January", "February", "March", "April", "May", "June", 
              "July", "August", "September", "October", "November", "December"]

    quarters = sorted(list(set(f"Q{d.quarter}" for d in all_dates))) if dates else ["Q1", "Q2", "Q3", "Q4"]

    return {
        "date_min": date_min, "date_max": date_max, 
        "departments": departments, "subcategories": subcats,
        "years": years, "months": months, "quarters": quarters
    }


def apply_filters(
    semantic: dict[str, pd.DataFrame],
    date_range: tuple,
    departments: Optional[list] = None,
    subcategories: Optional[list] = None,
) -> dict[str, pd.DataFrame]:
    """Return a new dict of filtered frames. Empty `departments`/`subcategories`
    list means "no restriction" (all included) — matches the common Streamlit
    multiselect UX where an empty selection should not hide everything."""
    start, end = date_range
    start = pd.Timestamp(start)
    end = pd.Timestamp(end) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)  # inclusive end-of-day

    dept_cols = {"sales": "Department", "purchase": "Department", "expense": "Department",
                 "inventory": "Department_Name", "target": "Department"}

    out = {}
    for key, df in semantic.items():
        if df is None or df.empty:
            out[key] = df
            continue
        d = df
        if "Date" in d.columns:
            d = d[(d["Date"] >= start) & (d["Date"] <= end)]
        if departments and key in dept_cols and dept_cols[key] in d.columns:
            d = d[d[dept_cols[key]].isin(departments)]
        if subcategories and key == "sales" and "SubCategory_Name" in d.columns:
            d = d[d["SubCategory_Name"].isin(subcategories)]
        out[key] = d
    return out


# ----------------------------------------------------------------------------
# 4. FINANCIAL KPIs  (Section 2 of the spec)
# ----------------------------------------------------------------------------
def compute_kpis(filtered: dict[str, pd.DataFrame]) -> dict:
    sales = filtered.get("sales")
    expense = filtered.get("expense")
    inventory = filtered.get("inventory")
    target = filtered.get("target")

    net_sales = float(sales["Net_Amount"].sum()) if sales is not None and not sales.empty else 0.0
    cogs = float(sales["Theoretical_COGS"].sum()) if sales is not None and not sales.empty else 0.0
    gross_profit = net_sales - cogs
    gross_margin_pct = (gross_profit / net_sales * 100.0) if net_sales else 0.0

    total_opex = float(expense["Amount"].sum()) if expense is not None and not expense.empty else 0.0
    net_profit = gross_profit - total_opex
    net_margin_pct = (net_profit / net_sales * 100.0) if net_sales else 0.0

    # Inventory value = latest snapshot per item within the filtered window
    # (summing every daily log would double count — a balance is a point in
    # time, not a period total).
    total_inventory_value = 0.0
    total_wastage_value = 0.0
    if inventory is not None and not inventory.empty:
        total_wastage_value = float(inventory["Wastage_Value"].sum())
        if "Item_ID" in inventory.columns and "Date" in inventory.columns:
            latest = (
                inventory.sort_values("Date")
                .drop_duplicates(subset="Item_ID", keep="last")
            )
            total_inventory_value = float(latest["Inventory_Value"].sum())
        else:
            total_inventory_value = float(inventory["Inventory_Value"].sum())

    target_total = float(target["Daily_Target_Amount"].sum()) if target is not None and not target.empty else 0.0
    sales_variance = net_sales - target_total
    target_variance_pct = (sales_variance / target_total * 100.0) if target_total else 0.0

    return {
        "net_sales": net_sales, "cogs": cogs, "gross_profit": gross_profit,
        "gross_margin_pct": gross_margin_pct, "total_opex": total_opex, "net_profit": net_profit,
        "net_margin_pct": net_margin_pct, "total_inventory_value": total_inventory_value,
        "total_wastage_value": total_wastage_value, "target_total": target_total,
        "sales_variance": sales_variance,
        "target_variance_pct": target_variance_pct,
    }


# ----------------------------------------------------------------------------
# 5. ANALYTICAL VIEWS  (Section 3 of the spec)
# ----------------------------------------------------------------------------
def sales_by_department_subcategory(sales: pd.DataFrame) -> pd.DataFrame:
    if sales is None or sales.empty:
        return pd.DataFrame(columns=["Department", "SubCategory_Name", "Net_Amount", "Quantity_Sold"])
    return (
        sales.groupby(["Department", "SubCategory_Name"], as_index=False)
        .agg(Net_Amount=("Net_Amount", "sum"), Quantity_Sold=("Quantity_Sold", "sum"))
    )


def sales_trend(sales: pd.DataFrame, freq: str = "D") -> pd.DataFrame:
    if sales is None or sales.empty or "Date" not in sales.columns:
        return pd.DataFrame(columns=["Date", "Net_Amount"])
    s = sales.dropna(subset=["Date"]).set_index("Date")
    if s.empty:
        return pd.DataFrame(columns=["Date", "Net_Amount"])
    trend = s["Net_Amount"].resample(freq).sum().reset_index()
    return trend


def top_menu_items(sales: pd.DataFrame, n: int = 10, by: str = "Net_Amount") -> pd.DataFrame:
    cols = ["Menu_Code", "Menu_Name", "Quantity_Sold", "Net_Amount"]
    if sales is None or sales.empty:
        return pd.DataFrame(columns=cols)
    grouped = sales.groupby(["Menu_Code", "Menu_Name"], as_index=False).agg(
        Quantity_Sold=("Quantity_Sold", "sum"), Net_Amount=("Net_Amount", "sum")
    )
    return grouped.sort_values(by, ascending=False).head(n)


def menu_summary_matrix(sales: pd.DataFrame) -> pd.DataFrame:
    cols = ["Menu_Code", "Menu_Name", "Total_Quantity_Sold", "Total_Net_Amount", "Avg_Net_Price"]
    if sales is None or sales.empty:
        return pd.DataFrame(columns=cols)
    grouped = sales.groupby(["Menu_Code", "Menu_Name"], as_index=False).agg(
        Total_Quantity_Sold=("Quantity_Sold", "sum"), Total_Net_Amount=("Net_Amount", "sum")
    )
    grouped["Avg_Net_Price"] = np.where(
        grouped["Total_Quantity_Sold"] > 0,
        grouped["Total_Net_Amount"] / grouped["Total_Quantity_Sold"],
        0.0,
    )
    return grouped.sort_values("Total_Net_Amount", ascending=False)


def purchase_by_department_time(purchase: pd.DataFrame, freq: str = "W") -> pd.DataFrame:
    cols = ["Date", "Department", "Total_Cost"]
    if purchase is None or purchase.empty or "Date" not in purchase.columns:
        return pd.DataFrame(columns=cols)
    p = purchase.dropna(subset=["Date"]).copy()
    if p.empty:
        return pd.DataFrame(columns=cols)
    p["Period"] = p["Date"].dt.to_period(freq).apply(lambda r: r.start_time)
    return p.groupby(["Period", "Department"], as_index=False)["Total_Cost"].sum().rename(columns={"Period": "Date"})


def purchase_department_totals(purchase: pd.DataFrame) -> pd.DataFrame:
    if purchase is None or purchase.empty:
        return pd.DataFrame(columns=["Department", "Total_Cost"])
    return purchase.groupby("Department", as_index=False)["Total_Cost"].sum().sort_values("Total_Cost", ascending=False)


def expense_breakdown(expense: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    cat_cols = ["Expense_Category", "Expense_Component", "Amount"]
    dept_cols = ["Department", "Amount"]
    if expense is None or expense.empty:
        return pd.DataFrame(columns=cat_cols), pd.DataFrame(columns=dept_cols)
    by_cat = expense.groupby(["Expense_Category", "Expense_Component"], as_index=False)["Amount"].sum()
    by_dept = expense.groupby("Department", as_index=False)["Amount"].sum().sort_values("Amount", ascending=False)
    return by_cat, by_dept


def inventory_value_by_department(inventory: pd.DataFrame) -> pd.DataFrame:
    if inventory is None or inventory.empty:
        return pd.DataFrame(columns=["Department_Name", "Inventory_Value"])
    if "Item_ID" in inventory.columns and "Date" in inventory.columns:
        latest = inventory.sort_values("Date").drop_duplicates(subset="Item_ID", keep="last")
    else:
        latest = inventory
    return (
        latest.groupby("Department_Name", as_index=False)["Inventory_Value"]
        .sum().sort_values("Inventory_Value", ascending=False)
    )


def wastage_by_department(inventory: pd.DataFrame) -> pd.DataFrame:
    if inventory is None or inventory.empty:
        return pd.DataFrame(columns=["Department_Name", "Wastage_Value"])
    return (
        inventory.groupby("Department_Name", as_index=False)["Wastage_Value"]
        .sum().sort_values("Wastage_Value", ascending=False)
    )


def target_vs_actual(sales: pd.DataFrame, target: pd.DataFrame, freq: str = "D") -> pd.DataFrame:
    """Daily/weekly Net Sales vs Daily Target, summed across whatever
    departments survived the global filter."""
    actual = sales_trend(sales, freq=freq).rename(columns={"Net_Amount": "Actual"})
    if target is None or target.empty or "Date" not in target.columns:
        tgt = pd.DataFrame(columns=["Date", "Target"])
    else:
        t = target.dropna(subset=["Date"]).set_index("Date")
        tgt = t["Daily_Target_Amount"].resample(freq).sum().reset_index().rename(
            columns={"Daily_Target_Amount": "Target"}
        )
    merged = pd.merge(actual, tgt, on="Date", how="outer").sort_values("Date")
    # Explicit numeric coercion: when the target sheet is empty/missing, `tgt`
    # has zero rows, and an outer-merge against an empty frame can leave the
    # "Target" column as dtype=object (all-NaN) instead of float64, which
    # would silently break downstream Plotly numeric axes.
    merged["Actual"] = pd.to_numeric(merged["Actual"], errors="coerce").fillna(0.0)
    merged["Target"] = pd.to_numeric(merged["Target"], errors="coerce").fillna(0.0)
    return merged


# ----------------------------------------------------------------------------
# 6. SYNTHETIC SAMPLE DATA  (lets the dashboard demo itself with zero setup)
# ----------------------------------------------------------------------------
def generate_sample_data(seed: int = 42, n_days: int = 90) -> dict[str, pd.DataFrame]:
    rng = np.random.default_rng(seed)
    departments = ["Bar", "Kitchen", "BBQ"]
    today = pd.Timestamp.today().normalize()
    dates = pd.date_range(end=today, periods=n_days, freq="D")

    # --- Dim_Menu_Master -----------------------------------------------------
    menu_items = {
        "Bar": [("Mojito", "Cocktails"), ("Old Fashioned", "Cocktails"), ("Craft Lager", "Beer"),
                ("House Red Wine", "Wine"), ("Espresso Martini", "Cocktails"), ("Whiskey Sour", "Cocktails")],
        "Kitchen": [("Margherita Pizza", "Mains"), ("Caesar Salad", "Starters"), ("Truffle Pasta", "Mains"),
                    ("Mushroom Soup", "Starters"), ("Chocolate Lava Cake", "Desserts"), ("Garlic Bread", "Starters")],
        "BBQ": [("BBQ Beef Ribs", "Mains"), ("Smoked Chicken", "Mains"), ("Grilled Lamb Chops", "Mains"),
                ("Pulled Pork Sandwich", "Mains"), ("Charred Corn", "Sides"), ("BBQ Brisket Platter", "Mains")],
    }
    menu_rows = []
    menu_id = 1
    for dept, items in menu_items.items():
        for name, cat in items:
            menu_rows.append({
                "Menu_ID": f"M{menu_id:03d}", "Menu_Name": name, "Department": dept,
                "Category": cat, "Selling_Price": round(rng.uniform(8, 45), 2),
            })
            menu_id += 1
    dim_menu = pd.DataFrame(menu_rows)
    dim_menu["Menu_Code"] = dim_menu["Menu_ID"].str.replace("M", "MC")

    # --- Dim_Recipe_BOM (2-3 ingredients per menu item) -----------------------
    rm_pool = [("RM01", "Chicken Breast", "Raw"), ("RM02", "Beef Cut", "Raw"), ("RM03", "Citrus Mix", "Raw"),
               ("RM04", "Premium Spirit", "Raw"), ("RM05", "Flour", "Raw"), ("RM06", "Cheese", "Raw"),
               ("RM07", "Tomato Sauce", "Raw"), ("RM08", "Mixed Greens", "Raw"), ("RM09", "BBQ Rub", "Raw"),
               ("RM10", "Packaging Box", "Packaging")]
    bom_rows = []
    for _, row in dim_menu.iterrows():
        n_ing = rng.integers(2, 4)
        chosen = rng.choice(len(rm_pool), size=n_ing, replace=False)
        for idx in chosen:
            rm_id, rm_name, rm_type = rm_pool[idx]
            usage_qty = round(rng.uniform(0.05, 0.8), 2)
            unit_cost = round(rng.uniform(2, 18), 2)
            bom_rows.append({
                "Menu_Code": row["Menu_Code"], "Menu_Name": row["Menu_Name"], "RM_ID": rm_id, "RM_Name": rm_name,
                "Usage_Qty": usage_qty, "Unit": "kg", "Type": rm_type, "Unit_Cost": unit_cost,
                "Sub_Cost": round(usage_qty * unit_cost, 2),
            })
    dim_bom = pd.DataFrame(bom_rows)

    # --- Dim_Staff -------------------------------------------------------------
    positions = {"Bar": "Bartender", "Kitchen": "Chef", "BBQ": "Grill Master"}
    staff_rows = []
    sid = 1
    for dept in departments:
        for _ in range(rng.integers(3, 6)):
            staff_rows.append({
                "Staff_ID": f"S{sid:03d}", "Staff_Name": f"Staff {sid}", "Position": positions[dept],
                "Department": dept, "Base_Salary": round(rng.uniform(1800, 4200), 2),
            })
            sid += 1
    dim_staff = pd.DataFrame(staff_rows)

    # --- Dim_Inventory -----------------------------------------------------------
    inv_items = []
    iid = 1
    for rm_id, rm_name, rm_type in rm_pool:
        dept = rng.choice(departments)
        inv_items.append({
            "Item_ID": f"I{iid:03d}", "Item_Name": rm_name, "Inventory_Department": dept,
            "Unit_Of_Measure": "kg", "Reorder_Level": round(rng.uniform(5, 20), 1),
        })
        iid += 1
    dim_inventory = pd.DataFrame(inv_items)

    # --- Fact_Sales --------------------------------------------------------------
    sales_rows = []
    sale_id = 1
    for d in dates:
        n_tx = rng.integers(25, 70)
        for _ in range(n_tx):
            menu_row = dim_menu.iloc[rng.integers(0, len(dim_menu))]
            qty = int(rng.integers(1, 5))
            gross = round(menu_row["Selling_Price"] * qty, 2)
            discount = round(gross * rng.choice([0, 0, 0, 0.05, 0.1]), 2)
            net = round(gross - discount, 2)
            staff_row = dim_staff[dim_staff["Department"] == menu_row["Department"]]
            staff_id = staff_row.sample(1, random_state=int(rng.integers(0, 1e6)))["Staff_ID"].iloc[0] if not staff_row.empty else None
            sales_rows.append({
                "Sale_ID": f"TXN{sale_id:06d}", "Date": d, "Menu_ID": menu_row["Menu_ID"], "Staff_ID": staff_id,
                "Menu_Code": menu_row["Menu_Code"], "Menu_Name": menu_row["Menu_Name"],
                "SubCategory_Name": menu_row["Category"], "Quantity_Sold": qty, "Gross_Amount": gross,
                "Foc": 0, "Discount_Amount": discount, "Net_Amount": net,
                "Income_Type": "Food" if menu_row["Department"] != "Bar" else "Beverage",
            })
            sale_id += 1
    fact_sales = pd.DataFrame(sales_rows)

    # --- Fact_Purchase -------------------------------------------------------------
    purchase_rows = []
    pid = 1
    for d in dates[::3]:  # purchases roughly every 3 days
        for dept in departments:
            n_items = rng.integers(2, 5)
            for _ in range(n_items):
                item = dim_inventory.iloc[rng.integers(0, len(dim_inventory))]
                qty = round(rng.uniform(5, 40), 1)
                unit_cost = round(rng.uniform(2, 18), 2)
                purchase_rows.append({
                    "Purchase_ID": f"P{pid:05d}", "Date": d, "Item_ID": item["Item_ID"], "Department": dept,
                    "Quantity_Purchased": qty, "Unit_Cost": unit_cost, "Total_Cost": round(qty * unit_cost, 2),
                })
                pid += 1
    fact_purchase = pd.DataFrame(purchase_rows)

    # --- Fact_Expense -------------------------------------------------------------
    expense_categories = {
        "Payroll": ["Salaries", "Overtime", "Staff Meals"],
        "Utilities": ["Electricity", "Water", "Gas"],
        "Rent": ["Base Rent", "CAM Charges"],
        "Marketing": ["Social Media", "Print Ads", "Promotions"],
        "Maintenance": ["Equipment Repair", "Cleaning"],
    }
    expense_rows = []
    eid = 1
    for d in dates[::7]:  # weekly expense postings
        for dept in departments:
            for cat, comps in expense_categories.items():
                comp = rng.choice(comps)
                expense_rows.append({
                    "Expense_ID": f"E{eid:05d}", "Date": d, "Department": dept,
                    "Expense_Category": cat, "Expense_Component": comp,
                    "Amount": round(rng.uniform(150, 2200), 2),
                })
                eid += 1
    fact_expense = pd.DataFrame(expense_rows)

    # --- Fact_Inventory -------------------------------------------------------------
    inv_rows = []
    ilid = 1
    running = {item["Item_ID"]: rng.uniform(20, 60) for item in inv_items}
    for d in dates[::2]:
        for item in inv_items:
            beg = running[item["Item_ID"]]
            received = round(rng.uniform(0, 15), 1)
            wastage = round(rng.uniform(0, 2.5), 2)
            sold_equiv = round(rng.uniform(2, 12), 1)
            end = max(0.0, round(beg + received - wastage - sold_equiv, 1))
            running[item["Item_ID"]] = end
            unit_cost_snap = round(rng.uniform(2, 18), 2)
            inv_rows.append({
                "Inventory_Log_ID": f"INV{ilid:06d}", "Date": d, "Item_ID": item["Item_ID"],
                "Department_Name": item["Inventory_Department"], "Beginning_Qty": beg, "Received_Qty": received,
                "Wastage_Qty": wastage, "Ending_Qty": end, "Unit_Cost_Snapshot": unit_cost_snap,
                "Inventory_Value": round(end * unit_cost_snap, 2),
            })
            ilid += 1
    fact_inventory = pd.DataFrame(inv_rows)

    # --- Fact_DailySales_Target -------------------------------------------------------------
    target_rows = []
    tid = 1
    base_targets = {"Bar": 1800, "Kitchen": 3200, "BBQ": 2400}
    for d in dates:
        for dept, base in base_targets.items():
            target_rows.append({
                "Target_ID": f"T{tid:05d}", "Date": d, "Department": dept,
                "Daily_Target_Amount": round(base * rng.uniform(0.9, 1.1), 2),
            })
            tid += 1
    fact_target = pd.DataFrame(target_rows)

    # --- Dim_Date -------------------------------------------------------------
    dim_date = pd.DataFrame({
        "Date": dates, "Year": dates.year, "Month": dates.month, "Month_Name": dates.strftime("%B"),
        "Quarter": dates.quarter, "Day_Of_Week": dates.strftime("%A"),
    })

    tables = {
        "Dim_Menu_Master": dim_menu.drop(columns=["Menu_Code"]),
        "Dim_Inventory": dim_inventory,
        "Dim_Staff": dim_staff,
        "Dim_Recipe_BOM": dim_bom,
        "Fact_Sales": fact_sales,
        "Fact_Purchase": fact_purchase,
        "Fact_Expense": fact_expense,
        "Fact_Inventory": fact_inventory,
        "Fact_DailySales_Target": fact_target,
        "Dim_Date": dim_date,
    }
    return _coerce_types(tables)
