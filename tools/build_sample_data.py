#!/usr/bin/env python3
"""
Regenerate data/sample-data.js + data/cleaned/*.csv from the two source Excel files.

Usage:
  python tools/build_sample_data.py
  python tools/build_sample_data.py --stock "path\\2 Daily Stock Report Packing Material.xlsx" --po "path\\17.12.2026.xlsx"

Defaults look for data/stock.xlsx and data/po.xlsx.
The cleaned CSVs in data/cleaned/ can be imported directly into Power BI Desktop.
"""
import argparse, csv, datetime, json, re
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent

def num(v):
    if v is None or (isinstance(v, str) and v.strip() in ("#REF!", "#VALUE!", "")):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return 0.0

def parse_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if v is None:
        return None
    s = str(v).strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except Exception:
            pass
    return None

def iso(d):
    return d.isoformat() if d else None

def classify(name):
    n = (name or "").lower()
    rules = [
        ("Non-Woven Bags", ["non woven", "non-woven"]),
        ("Hand / Cotton Bags", ["hand bag", "handbag", "cotton (canvas)", "canvas thaili"]),
        ("HDPE Bags", ["hdpe", "h.m.hdpe", "hm hdpe"]),
        ("Poly Films", ["poly film", "polyester film", "polyster film", "polyester"]),
        ("Standi Pouches", ["standi pouch", "standi pouche", "standup pouch"]),
        ("Paper Labels", ["paper label", "paper packet label"]),
        ("Cartons & Duplex Boxes", ["carton", "duplex box"]),
        ("Aluminium Foil", ["aluminium foil", "aluminum foil"]),
        ("Polythene Bags", ["polythene"]),
        ("Adv. Material", ["poster", "toran", "shelf strip"]),
        ("Other Packing", ["cross plate", "gum tape", "thread", "sticker"]),
    ]
    for label, keys in rules:
        if any(k in n for k in keys):
            return label
    if "bag" in n:
        return "Bags (Other)"
    if "pouch" in n:
        return "Pouches"
    if "film" in n:
        return "Films (Other)"
    return "Other Packing"

def find_header(rows, needle):
    needle = needle.lower()
    for i, r in enumerate(rows):
        cells = [str(c).strip().lower() if c is not None else "" for c in r]
        if any(needle == c or needle in c for c in cells):
            return i
    return None

def col_map(header_row):
    m = {}
    for idx, c in enumerate(header_row):
        if c is None:
            continue
        m[str(c).strip().lower()] = idx
    return m

def get(row, cmap, *names, default=None):
    for n in names:
        if n.lower() in cmap:
            idx = cmap[n.lower()]
            return row[idx] if idx < len(row) else default
    return default

# ---------------------------------------------------------------- stock file
def load_stock(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb["Current Stock"] if "Current Stock" in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))

    stock_date = None
    for r in rows[:6]:
        for c in r:
            if isinstance(c, (datetime.datetime, datetime.date)):
                stock_date = parse_date(c)
                break

    hi = find_header(rows, "item code")
    cmap = col_map(rows[hi])
    stock = []
    for r in rows[hi + 1:]:
        code = get(r, cmap, "item code")
        name = get(r, cmap, "item name")
        if code is None or name is None or str(code).strip() in ("", "0") or str(name).strip() in ("", "0"):
            continue
        qty = num(get(r, cmap, "currant stock qty", "current stock qty", "current stock", "stock qty"))
        pend = num(get(r, cmap, "in transit / pending order", "pending order"))
        tot = num(get(r, cmap, "total"))
        if tot == 0 and (qty or pend):
            tot = qty + pend
        stock.append({
            "code": str(code).strip(), "name": str(name).strip(),
            "qty": qty, "pending": pend, "total": tot,
            "monthlyAvg": None, "months": None, "remark": None,
            "perBagQty": None, "consumptionAvg": None,
        })
    by_code = {s["code"]: s for s in stock}

    # No Of Month Stock sheet -> cover months
    for sn in wb.sheetnames:
        if "month stock" in sn.lower():
            rows2 = list(wb[sn].iter_rows(values_only=True))
            hi2 = find_header(rows2, "item code")
            if hi2 is None:
                continue
            cm2 = col_map(rows2[hi2])
            for r in rows2[hi2 + 1:]:
                code = get(r, cm2, "item code")
                if code is None or str(code).strip() not in by_code:
                    continue
                rec = by_code[str(code).strip()]
                rec["monthlyAvg"] = num(get(r, cm2, "monthly avg"))
                mo = get(r, cm2, "no of month stock", "no. of month stock")
                rec["months"] = num(mo) if isinstance(mo, (int, float)) and mo != 0 else (0.0 if num(get(r, cm2, "monthly avg")) == 0 else None)
                # keep precise: use raw if numeric
                if isinstance(mo, (int, float)):
                    rec["months"] = float(mo)
                rec["perBagQty"] = num(get(r, cm2, "per bag qty"))
                rec["remark"] = (str(get(r, cm2, "remark")) if get(r, cm2, "remark") else None)
                break_after = False
            break

    # Consumption sheet -> avg
    for sn in wb.sheetnames:
        if "cusump" in sn.lower() or "consum" in sn.lower():
            rows3 = list(wb[sn].iter_rows(values_only=True))
            hi3 = find_header(rows3, "item code")
            if hi3 is None:
                continue
            cm3 = col_map(rows3[hi3])
            avg_key = [k for k in cm3 if "monthly avg" in k or "avg cons" in k or "avg consup" in k]
            for r in rows3[hi3 + 1:]:
                code = get(r, cm3, "item code")
                if code is None or str(code).strip() not in by_code:
                    continue
                rec = by_code[str(code).strip()]
                rec["consumptionAvg"] = num(r[cm3[avg_key[0]]]) if avg_key else None
            break

    for s in stock:
        s["category"] = classify(s["name"])
    return stock, stock_date

# ---------------------------------------------------------------- PO file
def load_pos(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb["Data"] if "Data" in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    hi = find_header(rows, "pur. doc.")
    if hi is None:
        hi = 0
    cmap = col_map(rows[hi])
    pos = []
    for r in rows[hi + 1:]:
        sup = get(r, cmap, "name of supplier", "supplier")
        if sup is None or str(sup).strip() == "" or str(sup).strip().lower() == "name of supplier":
            continue
        sup_str = str(sup).strip()
        sup_code = sup_str.split()[0] if sup_str.split() else ""
        sup_name = " ".join(sup_str.split()[1:]).strip() or sup_str
        pos.append({
            "supplier": sup_str, "supplierCode": sup_code, "supplierName": sup_name,
            "po": str(get(r, cmap, "pur. doc.", "po no", "po number") or "").strip(),
            "docDate": iso(parse_date(get(r, cmap, "doc. date", "doc date"))),
            "delivDate": iso(parse_date(get(r, cmap, "deliv.date", "deliv. date", "delivery date"))),
            "material": str(get(r, cmap, "material") or "").strip(),
            "item": str(get(r, cmap, "short text", "item") or "").strip(),
            "qty": num(get(r, cmap, "quantity")),
            "uom": str(get(r, cmap, "oun", "uom") or "").strip(),
            "grQty": num(get(r, cmap, "gr qty")),
            "toDeliver": num(get(r, cmap, "to be del.", "to be del")),
            "toInvoice": num(get(r, cmap, "to be inv.", "to be inv")),
            "price": num(get(r, cmap, "net price")),
            "remark": (str(get(r, cmap, "remark")) if get(r, cmap, "remark") else None),
        })
    for p in pos:
        p["category"] = classify(p["item"])
    return pos

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--stock", default=str(ROOT / "data" / "stock.xlsx"))
    ap.add_argument("--po", default=str(ROOT / "data" / "po.xlsx"))
    args = ap.parse_args()

    stock, stock_date = load_stock(args.stock)
    pos = load_pos(args.po)

    meta = {
        "company": "Malpani Products Pvt Ltd",
        "stockDate": iso(stock_date),
        "stockFile": Path(args.stock).name,
        "poFile": Path(args.po).name,
        "stockItems": len(stock),
        "poLines": len(pos),
        "generatedNote": "Built by tools/build_sample_data.py from the two source Excel files.",
    }
    payload = {"meta": meta, "stock": stock, "pos": pos}

    out_js = ROOT / "data" / "sample-data.js"
    out_js.write_text(
        "// Auto-generated by tools/build_sample_data.py — do not edit by hand.\n"
        "window.SAMPLE_DATA = " + json.dumps(payload, ensure_ascii=False, indent=1) + ";\n",
        encoding="utf-8")

    cleaned = ROOT / "data" / "cleaned"
    cleaned.mkdir(parents=True, exist_ok=True)

    with open(cleaned / "stock.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ItemCode", "ItemName", "Category", "CurrentStockQty", "PendingOrderQty", "TotalQty", "MonthlyAvg", "MonthsCover", "ConsumptionAvg", "Remark"])
        for s in stock:
            w.writerow([s["code"], s["name"], s["category"], s["qty"], s["pending"], s["total"], s["monthlyAvg"], s["months"], s["consumptionAvg"], s["remark"] or ""])

    with open(cleaned / "po.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Supplier", "SupplierCode", "SupplierName", "PONumber", "PODate", "DeliveryDate", "MaterialCode", "Item", "Category", "OrderQty", "UOM", "ReceivedQty", "BalanceToDeliver", "BalanceToInvoice", "NetPrice", "POValue", "BalanceValue", "Remark"])
        for p in pos:
            w.writerow([p["supplier"], p["supplierCode"], p["supplierName"], p["po"], p["docDate"] or "", p["delivDate"] or "", p["material"], p["item"], p["category"], p["qty"], p["uom"], p["grQty"], p["toDeliver"], p["toInvoice"], p["price"], round(p["qty"] * p["price"], 2), round(p["toDeliver"] * p["price"], 2), p["remark"] or ""])

    print(f"stock={len(stock)} pos={len(pos)} stockDate={iso(stock_date)}")
    print(f"wrote {out_js}")
    print(f"wrote {cleaned/'stock.csv'} and {cleaned/'po.csv'}")

if __name__ == "__main__":
    main()
