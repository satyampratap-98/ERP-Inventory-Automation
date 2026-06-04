from flask import Flask, render_template, request, jsonify
from datetime import datetime, timedelta
import json
import math
import pandas as pd

app = Flask(__name__)

# ─────────────────────────────────────────────────────────────────
#  RAW DATA  (mirrors Excel Sheet1 rows 2–6 + supplier breakdown)
comp_df =pd.read_csv("./assets/bom_sle_merged.csv")

# Normalize column names (lowercase, strip spaces)
comp_df.columns = comp_df.columns.str.strip().str.lower()

def get_col(df, possible_names):
    for name in possible_names:
        if name in df.columns:
            return name
    raise Exception(f"Missing required column. Tried: {possible_names}")

# Map columns safely
col_code  = get_col(comp_df, ["item_code_(items)"])
col_bom   = get_col(comp_df, ["qty_(items)"])
col_avail = get_col(comp_df, ["balance_qty"])
col_rate  = get_col(comp_df, ["rate_(items)"])
col_uom   = get_col(comp_df, ["stock_uom"])

# Convert into COMPONENTS list (your system format)
COMPONENTS = []

for _, row in comp_df.iterrows():
    COMPONENTS.append({
        "code":  row[col_code],
        "bom":   float(row[col_bom]),
        "avail": float(row[col_avail]),
        "rate":  float(row[col_rate]),
        "uom":   row[col_uom] if col_uom in row else "Nos"
    })
    
sup_df = pd.read_csv("./assets/inventory_price_list.csv")
sup_df.columns = sup_df.columns.str.strip().str.lower()

col_s_code     = get_col(sup_df, [ "item_code_(items)"])
col_supplier   = get_col(sup_df, ["supplier"])
col_s_rate     = get_col(sup_df, ["rate"])

# ── Load average delivery days CSV
deli_df = pd.read_csv("./assets/average_deli._days.csv")
deli_df.columns = deli_df.columns.str.strip().str.lower()
# Build a lookup dict:  (supplier, item_code) -> avg_delivery_days
deli_lookup = {}
for _, r in deli_df.iterrows():
    key = (str(r["supplier"]).strip(), str(r["item_code_(items)"]).strip())
    deli_lookup[key] = math.ceil(float(r["delivery"]))

SUPPLIERS = []

for _, row in sup_df.iterrows():
    supplier_name = str(row[col_supplier]).strip()
    item_code     = str(row[col_s_code]).strip()
    avg_days      = deli_lookup.get((supplier_name, item_code), None)
    SUPPLIERS.append({
        "code":     item_code,
        "supplier": supplier_name,
        "rate":     float(row[col_s_rate]),
        "avg_delivery_days": avg_days,
    })
# ─────────────────────────────────────────────────────────────────
# RC_COMPONENTS = pd.read_csv("/bom_sle_mergedcsv")
# COMPONENTS = []
# for c in RC_COMPONENTS:
#     print(c)

# [
#     {"code": "NAND Flash Memory Chip",    "bom": 1,  "avail": 10000, "rate": 45, "uom": "Nos"},
#     {"code": "Plastic/Metal Casing",      "bom": 1,  "avail": 11000, "rate": 20, "uom": "Nos"},
#     {"code": "Solder Paste",              "bom": 2,  "avail": 25000, "rate": 10, "uom": "grams"},
#     {"code": "Packaging Material",        "bom": 1,  "avail": 19800, "rate": 10, "uom": "set"},
#     {"code": "SMD Resistors/Capacitors",  "bom": 10, "avail": 85000, "rate": 45, "uom": "Nos"},
# ]

# SUPPLIERS = [
#     {"code": "NAND Flash Memory Chip",    "supplier": "Akash infra",   "rate": 50},
#     {"code": "NAND Flash Memory Chip",    "supplier": "kuldeep cons.", "rate": 45},
#     {"code": "NAND Flash Memory Chip",    "supplier": "sahu infra",    "rate": 55},
#     {"code": "Plastic/Metal Casing",      "supplier": "Akash infra",   "rate": 25},
#     {"code": "Plastic/Metal Casing",      "supplier": "kuldeep cons.", "rate": 20},
#     {"code": "Plastic/Metal Casing",      "supplier": "sahu infra",    "rate": 30},
#     {"code": "Solder Paste",              "supplier": "Akash infra",   "rate": 10},
#     {"code": "Solder Paste",              "supplier": "kuldeep cons.", "rate": 15},
#     {"code": "Solder Paste",              "supplier": "sahu infra",    "rate": 10},
#     {"code": "Packaging Material",        "supplier": "Akash infra",   "rate": 15},
#     {"code": "Packaging Material",        "supplier": "kuldeep cons.", "rate": 10},
#     {"code": "Packaging Material",        "supplier": "sahu infra",    "rate": 10},
#     {"code": "SMD Resistors/Capacitors",  "supplier": "Akash infra",   "rate": 45},
#     {"code": "SMD Resistors/Capacitors",  "supplier": "kuldeep cons.", "rate": 45},
#     {"code": "SMD Resistors/Capacitors",  "supplier": "sahu infra",    "rate": 50},
# ]


# ─────────────────────────────────────────────────────────────────
#  RISK STATUS HELPERS
# ─────────────────────────────────────────────────────────────────
REORDER_THRESHOLD = 7   # days of remaining stock → REORDER
LOW_THRESHOLD     = 10  # days of remaining stock → LOW STOCK


def risk_main(remaining, man_day, bom):
    """
    Status based on how many production-days of stock remain.
    days_of_stock = remaining / (man_day * bom)
    """
    denominator = man_day * bom
    if denominator <= 0:
        return "CHECK DATA"
    days = remaining / denominator                                      
    if   days < REORDER_THRESHOLD: return "REORDER"
    elif days < LOW_THRESHOLD:     return "LOW STOCK"
    else:                          return "STOCK OK"


def risk_next(remaining, man_day, bom):
    """
    Same days-based logic reused for the 'next order' column (AA).
    """
    denominator = man_day * bom
    if denominator <= 0:
        return "CHECK DATA"
    try:
        days = remaining / denominator
        if   days < REORDER_THRESHOLD: return "REORDER"
        elif days < LOW_THRESHOLD:     return "LOW STOCK"
        else:                          return "STOCK OK"
    except Exception:
        return "CHECK DATA"

def get_supplier_breakdown(qty_to_manufacture, man_day):
    """
    Fully independent supplier breakdown.
    Uses only COMPONENTS + SUPPLIERS raw data + qty_to_manufacture.
    No dependency on Work Order Timeline (S/T/U/V/W/X fields).
    """
    rows = []
    sorted_suppliers = {}
    for s in SUPPLIERS:
        # Find matching component
        comp = next((c for c in COMPONENTS if c["code"] == s["code"]), None)
        if comp is None:
            continue
        bom   = comp["bom"]
        avail = comp["avail"]
        rate  = comp["rate"]

        # How much raw material is needed for this order
        rm_needed = qty_to_manufacture * bom
        # How much needs to be reordered (can't be negative)
        reorder = max(0, rm_needed - avail)
        # Tentative cost at this supplier's specific rate
        tent_cost = reorder * s["rate"]
        # Remaining stock after fulfilling order
        remaining = max(0, avail - rm_needed)
        # Days-based risk status
        risk = risk_main(remaining, man_day, bom)
        data = {
            "code":      s["code"], 
            "supplier":  s["supplier"],
            "rate":      s["rate"],
            "reorder":   reorder,
            "tent_cost": tent_cost,
            "risk":      risk,
            "avg_delivery_days": s.get("avg_delivery_days"),
        }
        rows.append(data)

        if sorted_suppliers.get(s["code"]):
            sorted_suppliers[s["code"]].append(data)
        else:
            sorted_suppliers[s["code"]] = [data]

    final_supplier = []

    for i in list(sorted_suppliers.values()):
        for j in i:
            final_supplier.append(j)
    
    return final_supplier


#  Implements every Excel formula A–AB exactly
# ─────────────────────────────────────────────────────────────────
def calculate(qty_to_manufacture, item_man_day, del_date_str, start_date_str=None):
    qty_ordered   = qty_to_manufacture   # Total units to manufacture in this work order
    items_per_day = item_man_day         # Production capacity: items produced per day

    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    # Start date = today + 1 calendar day — weekends NOT skipped (all 7 days count)
    planned_start_date = today + timedelta(days=1)

    # start_date can be overridden via API for internal use, but the UI never sends it
    if start_date_str:
        start_date = datetime.strptime(start_date_str, "%Y-%m-%d")
    else:
        start_date = planned_start_date

    delivery_date = datetime.strptime(del_date_str, "%Y-%m-%d")

    # Work order duration = qty / rate  (plain calendar days — no weekend skipping)
    wo_duration_days = qty_ordered / items_per_day

    # Expected delivery = start_date + ceil(duration) calendar days
    expected_delivery_date = start_date + timedelta(days=math.ceil(wo_duration_days))

    # Items completed by delivery date = (delivery_date - current_date) * items_per_day
    days_to_delivery = max(0, (delivery_date - today).days)
    completed_by_delivery = days_to_delivery * items_per_day

    # Feasible if expected delivery is on or before user-requested delivery date
    order_feasible_by_delivery = expected_delivery_date <= delivery_date

    # ── Per-component calculations
    comp_results = []
    for c in COMPONENTS:
        # Max units producible from available stock of this component
        max_units_possible = c["avail"] / c["bom"]
        # Total raw material consumed for the full order
        rm_consumed = qty_ordered * c["bom"]
        # Stock remaining after fulfilling the order (floored at 0)
        stock_remaining = max(0, c["avail"] - rm_consumed)
        # Shortfall qty that needs to be reordered (floored at 0)
        reorder_qty = max(0, rm_consumed - c["avail"])
        # Tentative procurement cost for the shortfall
        tentative_cost = reorder_qty * c["rate"]
        # Fraction of available inventory consumed by this order
        inventory_used_pct = rm_consumed / c["avail"]
        # Risk level based on how many production days the remaining stock covers
        risk_status = risk_main(stock_remaining, items_per_day, c["bom"])
        # Units producible from remaining stock alone (no new purchase)
        units_from_remaining = stock_remaining / c["bom"]

        # Producible units from this component considering inventory cap
        producible_from_comp = min(qty_ordered, max_units_possible)
        # Unproducible qty if this component were the bottleneck
        unproducible_from_comp = max(0, qty_ordered - max_units_possible)

        comp_results.append({
            "code":                c["code"],
            "bom":                 c["bom"],
            "avail":               c["avail"],
            "rate":                c["rate"],
            "uom":                 c["uom"],
            "max_units_possible":  max_units_possible,
            "rm_consumed":         rm_consumed,
            "stock_remaining":     stock_remaining,
            "reorder_qty":         reorder_qty,
            "tentative_cost":      tentative_cost,
            "inventory_used_pct":  inventory_used_pct,
            "risk_status":         risk_status,
            "units_from_remaining":units_from_remaining,
            "producible_units":    producible_from_comp,
            "unproducible_units":  unproducible_from_comp,
        })

    # Bottleneck: min producible units across all components
    max_producible_units = min(c["max_units_possible"] for c in comp_results)

    # Total tentative procurement cost across all components
    total_tentative_cost = sum(c["tentative_cost"] for c in comp_results)

    # Max units producible from remaining stock without any new purchase
    qty_without_investment = min(c["units_from_remaining"] for c in comp_results)

    # Next order anchor: smallest non-zero remaining stock value
    remaining_vals = [c["stock_remaining"] for c in comp_results]
    zero_count     = sum(1 for v in remaining_vals if v == 0)
    if zero_count > 0:
        non_zero = sorted(v for v in remaining_vals if v > 0)
        next_order_anchor = non_zero[0] if non_zero else 0
    else:
        next_order_anchor = min(remaining_vals)

    # ── Next order plan per component
    for idx, c in enumerate(comp_results):
        # Qty of this component needed for the next production batch
        next_batch_rm_needed = next_order_anchor if idx == 0 else next_order_anchor * c["bom"]
        # How much needs to be reordered for the next batch
        next_reorder_qty = max(0, next_batch_rm_needed - c["stock_remaining"])
        # Risk status for next order based on current remaining stock
        next_risk_status = risk_next(c["stock_remaining"], items_per_day, c["bom"])
        # Tentative cost of the next reorder at current rate
        next_tentative_cost = next_reorder_qty * c["rate"]
        c.update({
            "next_batch_rm_needed": next_batch_rm_needed,  # formerly Y
            "next_reorder_qty":     next_reorder_qty,      # formerly Z
            "next_risk_status":     next_risk_status,      # formerly AA
            "next_tentative_cost":  next_tentative_cost,   # formerly AB
        })

    # Total tentative cost for the entire next order
    next_order_total_cost = sum(c["next_tentative_cost"] for c in comp_results)

    # Overall producible = bottleneck (min across all components)
    overall_producible   = int(min(c["producible_units"] for c in comp_results))
    overall_unproducible = max(0, qty_ordered - overall_producible)

    # Tentative cost for the unproducible quantity (reorder cost)
    unproducible_cost = sum(c["tentative_cost"] for c in comp_results)

    # Supplier breakdown — fully independent, no timeline dependency
    supplier_rows = get_supplier_breakdown(qty_ordered, items_per_day)

    # Capacity shortfall: true when production cannot complete by delivery date
    capacity_shortfall = completed_by_delivery < qty_ordered

    # Material shortfall: true when inventory is insufficient for the full order
    material_shortfall = overall_unproducible > 0

    # Both shortfalls simultaneously
    both_shortfall = capacity_shortfall and material_shortfall

    # Traffic-light status for UI sidebar/modal
    # GREEN  = materials sufficient AND capacity sufficient — fully feasible
    # YELLOW = capacity shortfall BUT materials are sufficient (time problem, not procurement)
    # RED    = material shortfall exists (procurement required); may also have capacity shortfall
    if material_shortfall and capacity_shortfall :
        traffic_light = "red"
    elif not capacity_shortfall and material_shortfall:
        traffic_light = "red"
    elif capacity_shortfall or not order_feasible_by_delivery:
        traffic_light = "yellow"
    else:
        traffic_light = "green"

    return {
        "qty_ordered":                qty_ordered,
        "items_per_day":              items_per_day,
        "max_producible_units":       max_producible_units,
        "total_tentative_cost":       total_tentative_cost,
        "qty_without_investment":     qty_without_investment,
        "wo_duration_days":           wo_duration_days,
        "completed_by_delivery":      completed_by_delivery,
        "order_feasible_by_delivery": order_feasible_by_delivery,
        "capacity_shortfall":         capacity_shortfall,
        "material_shortfall":         material_shortfall,
        "both_shortfall":             both_shortfall,
        "traffic_light":              traffic_light,
        "next_order_anchor":          next_order_anchor,
        "next_order_total_cost":      next_order_total_cost,
        "delivery_date_fmt":          delivery_date.strftime("%d/%m/%Y"),
        # NOTE: planned_start_date is intentionally NOT returned — backend only (T+1 rule)
        "expected_delivery_date_fmt": expected_delivery_date.strftime("%m/%d/%Y"),
        "overall_producible":         overall_producible,
        "overall_unproducible":       overall_unproducible,
        "unproducible_units":         max(0, qty_ordered - int(completed_by_delivery)),
        "unproducible_cost":          unproducible_cost,
        "components":                 comp_results,
        "suppliers":                  supplier_rows,
    }


# ─────────────────────────────────────────────────────────────────
#  ROUTES
# ─────────────────────────────────────────────────────────────────
# ── Pre-compute Delivery Intelligence data (supplier x item pivot)
def get_delivery_intel():
    """Build per-item summary: fastest supplier (min avg_days) and cheapest supplier (min rate)."""
    # Build per-item: {item: {supplier: {days, rate}}}
    by_item = {}
    for s in SUPPLIERS:
        supplier = s["supplier"]
        item     = s["code"]
        days     = s.get("avg_delivery_days")
        rate     = s.get("rate")
        if item not in by_item:
            by_item[item] = {}
        by_item[item][supplier] = {"days": days, "rate": rate}

    # Compute fastest (min days) and cheapest (min rate) per item
    intel = {}
    for item, sup_map in by_item.items():
        valid_days = {sup: v["days"] for sup, v in sup_map.items() if v["days"] is not None}
        valid_rate = {sup: v["rate"] for sup, v in sup_map.items() if v["rate"] is not None}
        fastest  = min(valid_days, key=valid_days.get) if valid_days else "—"
        cheapest = min(valid_rate, key=valid_rate.get) if valid_rate else "—"
        fastest_days  = valid_days.get(fastest)
        cheapest_days  = valid_days.get(cheapest)
        cheapest_rate = valid_rate.get(cheapest)
        fastest_rate = valid_rate.get(fastest)
        intel[item] = {
            "fastest":       fastest,
            "fastest_days":  fastest_days,
            "cheapest_days":  cheapest_days,
            "cheapest":      cheapest,
            "cheapest_rate": cheapest_rate,
            "fastest_rate": fastest_rate,
        }
        
    return intel


@app.route("/")
def index():
    """Render dashboard with default values"""
    # Default delivery date = today + 1 business day
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    default_del = today + timedelta(days=1)
    if default_del.weekday() == 5:   # Saturday → Monday
        default_del += timedelta(days=2)
    elif default_del.weekday() == 6: # Sunday → Monday
        default_del += timedelta(days=1)
    default_del_str = default_del.strftime("%Y-%m-%d")

    data = calculate(
        qty_to_manufacture=5000,
        item_man_day=1000,
        del_date_str=default_del_str,
    )
    deli_intel = get_delivery_intel()
    return render_template("index.html", data=data,
                           qty=5000, man_day=1000,
                           del_date=default_del_str,
                           deli_intel=deli_intel)


@app.route("/api/calculate", methods=["POST"])
def api_calculate():
    """JSON endpoint — called by JS on every input change"""
    body = request.get_json()
    try:
        result = calculate(
            qty_to_manufacture=int(body.get("qty", 5000)),
            item_man_day=int(body.get("man_day", 1000)),
            del_date_str=body.get("del_date") or (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d"),
            # start_date intentionally not accepted from client — T+1 is backend-only (Hush Rule)
        )
        return jsonify({"status": "ok", "data": result})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 400


@app.route("/api/next_order", methods=["POST"])
def api_next_order():
    """
    Compute the Next Order Planning breakdown for a given next_order_qty,
    using the post-current-order remaining stock sent from the frontend.

    Body JSON:
      {
        "next_order_qty": 2000,
        "man_day": 1000,
        "remaining": { "ComponentCode": 1234.0, ... }   ← from frontend _latestRemaining
      }
    """
    body = request.get_json()
    print(body)
    try:
        next_qty  = int(body.get("next_order_qty", 1000))
        man_day   = int(body.get("man_day", 1000))
        remaining = body.get("remaining", {})   # dict: code -> stock_remaining

        rows = []
        for c in COMPONENTS:
            code  = c["code"]
            bom   = c["bom"]
            uom   = c["uom"]
            rate  = c["rate"]

            print('code', remaining.get(code))

            # Available qty = remaining stock from the previous work order
            avail_next = float(remaining.get(code, 0.0))

            # Max units producible from this remaining stock
            max_units = avail_next / bom if bom > 0 else 0.0

            # Raw material needed for the next order
            rm_needed = next_qty * bom

            # How much stock is left after the next order
            stock_after = max(0.0, avail_next - rm_needed)

            # How much needs to be reordered
            reorder_qty = max(0.0, rm_needed - avail_next)

            # Tentative procurement cost at component's standard rate
            tentative_cost = reorder_qty * rate

            # Inventory utilisation for this next order
            inv_used_pct = (rm_needed / avail_next) if avail_next > 0 else 1.0

            # Producible / unproducible for this next order
            units_producible = min(next_qty, max_units)
            unproducible     = max(0.0, next_qty - max_units)

            # Risk status based on remaining stock after next order
            risk = risk_next(stock_after, man_day, bom)

            rows.append({
                "code":           code,
                "bom":            bom,
                "uom":            uom,
                "rate":           rate,
                "avail_next":     avail_next,
                "max_units":      max_units,
                "rm_needed":      rm_needed,
                "stock_after":    stock_after,
                "reorder_qty":    reorder_qty,
                "tentative_cost": tentative_cost,
                "inv_used_pct":   min(inv_used_pct, 1.0),
                "units_producible": units_producible,
                "unproducible":   unproducible,
                "risk":           risk,
            })

        # Overall summary for the next order
        overall_producible   = int(min(r["units_producible"] for r in rows)) if rows else 0
        overall_unproducible = max(0, next_qty - overall_producible)
        total_cost           = sum(r["tentative_cost"] for r in rows)

        # Supplier breakdown for the next order qty (using remaining as avail)
        # Build supplier rows with next-order context
        sup_rows = []
        sorted_sup = {}
        for s in SUPPLIERS:
            comp = next((c for c in COMPONENTS if c["code"] == s["code"]), None)
            if comp is None:
                continue
            avail_next = float(remaining.get(s["code"], 0.0))
            bom        = comp["bom"]
            rm_needed  = next_qty * bom
            reorder    = max(0.0, rm_needed - avail_next)
            tent_cost  = reorder * s["rate"]
            rem_after  = max(0.0, avail_next - rm_needed)
            risk       = risk_next(rem_after, man_day, bom)
            entry = {
                "code":              s["code"],
                "supplier":          s["supplier"],
                "rate":              s["rate"],
                "reorder":           reorder,
                "tent_cost":         tent_cost,
                "risk":              risk,
                "avg_delivery_days": s.get("avg_delivery_days"),
            }
            sup_rows.append(entry)
            sorted_sup.setdefault(s["code"], []).append(entry)

        final_sup = [item for group in sorted_sup.values() for item in group]

        return jsonify({
            "status": "ok",
            "data": {
                "next_order_qty":      next_qty,
                "overall_producible":  overall_producible,
                "overall_unproducible": overall_unproducible,
                "total_cost":          total_cost,
                "rows":                rows,
                "suppliers":           final_sup,
            }
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 400


@app.route("/api/update_inventory", methods=["POST"])
def api_update_inventory():
    """
    Dynamically override the available stock of one or more components
    and return a fresh calculate() result.

    Body JSON:
      {
        "overrides":  { "ComponentCode": new_avail_qty, ... },
        "qty":        5000,
        "man_day":    1000,
        "del_date":   "2025-06-10"
      }
    Overrides are applied in-memory for this request only.
    """
    body = request.get_json()
    overrides = body.get("overrides", {})
    qty      = int(body.get("qty", 5000))
    man_day  = int(body.get("man_day", 1000))
    del_date = body.get("del_date") or (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d")

    original_avail = {}
    for c in COMPONENTS:
        if c["code"] in overrides:
            original_avail[c["code"]] = c["avail"]
            c["avail"] = float(overrides[c["code"]])
    try:
        result = calculate(qty_to_manufacture=qty, item_man_day=man_day, del_date_str=del_date)
        return jsonify({"status": "ok", "data": result})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 400
    finally:
        for c in COMPONENTS:
            if c["code"] in original_avail:
                c["avail"] = original_avail[c["code"]]


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5001))
    debug = os.environ.get("DEBUG", "false").lower() == "true"
    app.run(host="0.0.0.0", port=port, debug=debug)
