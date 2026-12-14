#!/usr/bin/env python3
"""7 Mile House catering menu builder.

Reads MenuCatalog.xlsx and writes menu.js (the menu the order page loads).
Photos: put originals in the 'photos' folder; they are shrunk into 'images'.

Usage:  python build_menu.py            (Windows: py build_menu.py)
"""
import json, os, re, sys
try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("Missing a library. Run this once, then try again:\n    pip install openpyxl pillow")
try:
    from PIL import Image, ImageOps
except ImportError:
    Image = None

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(HERE, "MenuCatalog.xlsx")
PHOTOS = os.path.join(HERE, "photos")
IMAGES = os.path.join(HERE, "images")
OUT = os.path.join(HERE, "menu.js")
MAX_W = 900  # pixel width of web images

SECTIONS = {  # sheet name -> (variable, grouped?)
    "Most Popular": ("MOST_POPULAR", False), "Grazing Tables": ("GRAZING", False),
    "Appetizers & Finger Foods": ("APPS_GROUPS", True), "Salads": ("SALADS", False),
    "Mains": ("MAINS_GROUPS", True), "Sides": ("SIDES", False),
    "Desserts": ("DESSERTS_GROUPS", True), "Beverages": ("BEV_GROUPS", True),
}
errors, warnings = [], []

def txt(v):
    return "" if v is None else str(v).strip()
def num(v, where):
    if v is None or txt(v) == "": return None
    try:
        f = float(str(v).replace("$", "").replace(",", ""))
    except ValueError:
        errors.append(f"{where}: '{v}' is not a number"); return None
    return int(f) if f == int(f) else f
def rows(ws):
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if any(txt(c) for c in r): yield n, r

def process_image(name):
    name = txt(name)
    if not name: return None
    stem = os.path.splitext(os.path.basename(name))[0]
    safe = re.sub(r"[^A-Za-z0-9_-]+", "-", stem).strip("-").lower() or "image"
    out_name = safe + ".jpg"
    out_path = os.path.join(IMAGES, out_name)
    src = None
    for cand in (name, name + ".jpg", name + ".jpeg", name + ".png"):
        p = os.path.join(PHOTOS, cand)
        if os.path.isfile(p): src = p; break
    if src and Image is not None:
        os.makedirs(IMAGES, exist_ok=True)
        im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
        if im.width > MAX_W: im = im.resize((MAX_W, round(im.height * MAX_W / im.width)), Image.LANCZOS)
        im.save(out_path, "JPEG", quality=82, optimize=True, progressive=True)
        print(f"  resized {name} -> images/{out_name}")
    elif src and Image is None:
        warnings.append("Pillow isn't installed, so photos can't be shrunk: pip install pillow"); return None
    if not os.path.isfile(out_path):
        warnings.append(f"Photo not found: '{name}' (put it in the photos folder). Item shown without a picture.")
        return None
    return "images/" + out_name

def main():
    if not os.path.isfile(XLSX): sys.exit("MenuCatalog.xlsx not found next to this script.")
    wb = load_workbook(XLSX, data_only=True)
    for s in ("Items", "Sizes", "Options"):
        if s not in wb.sheetnames: sys.exit(f"The workbook is missing the '{s}' sheet.")

    sizes = {}
    for n, r in rows(wb["Sizes"]):
        iid, label, price = txt(r[0]), txt(r[1]), num(r[2], f"Sizes row {n}")
        if not iid or not label or price is None: errors.append(f"Sizes row {n}: needs Item ID, Size name and Price"); continue
        sizes.setdefault(iid, []).append({"label": label, "price": price})

    mods = {}
    for n, r in rows(wb["Options"]):
        iid, gname, ctype, req, mn, mx, choice, delta, dbs = [r[i] if i < len(r) else None for i in range(9)]
        iid, gname, choice = txt(iid), txt(gname), txt(choice)
        if not iid or not gname or not choice: errors.append(f"Options row {n}: needs Item ID, Group name and Choice"); continue
        g = mods.setdefault(iid, {}).setdefault(gname, {"label": gname,
            "type": "checkbox" if txt(ctype).lower().startswith("sev") else "radio",
            "required": txt(req).lower() in ("yes", "y", "true", "1"),
            "_min": num(mn, f"Options row {n}"), "_max": num(mx, f"Options row {n}"), "options": []})
        op = {"label": choice}
        d = num(delta, f"Options row {n}")
        if d: op["delta"] = d
        if txt(dbs):
            try: op["deltaBySize"] = [int(float(x)) if float(x) == int(float(x)) else float(x) for x in txt(dbs).split(",")]
            except ValueError: errors.append(f"Options row {n}: 'Extra price by size' must look like 15,30")
        g["options"].append(op)

    out = {v[0]: [] for v in SECTIONS.values()}
    groups = {v[0]: {} for v in SECTIONS.values() if v[1]}
    seen, used_sizes, used_mods = set(), set(), set()
    for n, r in rows(wb["Items"]):
        r = list(r) + [None] * (11 - len(r))
        iid, sec, grp, name, desc, price, tags, minq, note, img, show = r[:11]
        iid, sec, grp, name = txt(iid), txt(sec), txt(grp), txt(name)
        if txt(show).lower() in ("no", "n", "false", "0", "hide"): continue
        where = f"Items row {n} ({name or iid})"
        if not iid: errors.append(f"{where}: missing Item ID"); continue
        if iid in seen: errors.append(f"{where}: Item ID '{iid}' is used twice"); continue
        seen.add(iid)
        if sec not in SECTIONS: errors.append(f"{where}: Section '{sec}' isn't one of: " + ", ".join(SECTIONS)); continue
        if not name: errors.append(f"{where}: missing Name"); continue
        var, grouped = SECTIONS[sec]
        item = {"name": name}
        if txt(desc): item["desc"] = txt(desc)
        p = num(price, where)
        if iid in sizes:
            item["sizes"] = sizes[iid]; used_sizes.add(iid)
            if p is not None: warnings.append(f"{where}: has sizes, so the single Price is ignored.")
        elif p is not None: item["price"] = p
        else: errors.append(f"{where}: needs a Price or rows on the Sizes sheet")
        tg = [t.strip().upper() for t in re.split(r"[,;/ ]+", txt(tags)) if t.strip()]
        bad = [t for t in tg if t not in ("V", "VG", "GF")]
        if bad: errors.append(f"{where}: unknown tag {bad} (use V, VG, GF)")
        if tg: item["tags"] = tg
        q = num(minq, where)
        if q: item["minQty"] = q
        if txt(note): item["info"] = txt(note)
        if iid in mods:
            used_mods.add(iid); ml = []
            for g in mods[iid].values():
                m = {"label": g["label"], "type": g["type"], "required": g["required"]}
                if g["_min"] is not None: m["min"] = g["_min"]
                if g["_max"] is not None: m["max"] = g["_max"]
                m["options"] = g["options"]; ml.append(m)
            item["mods"] = ml
        im = process_image(img)
        if im: item["img"] = im
        if grouped:
            if not grp: errors.append(f"{where}: Section '{sec}' needs a Group"); continue
            if grp not in groups[var]:
                groups[var][grp] = {"label": grp, "items": []}; out[var].append(groups[var][grp])
            groups[var][grp]["items"].append(item)
        else:
            out[var].append(item)
    for iid in set(sizes) - used_sizes: warnings.append(f"Sizes sheet: Item ID '{iid}' doesn't match any shown item.")
    for iid in set(mods) - used_mods: warnings.append(f"Options sheet: Item ID '{iid}' doesn't match any shown item.")

    for w in warnings: print("WARNING:", w)
    if errors:
        print("\nPlease fix these in the spreadsheet, then run again (menu.js was NOT changed):")
        for e in errors: print("  -", e)
        sys.exit(1)
    with open(OUT, "w", encoding="utf-8") as f:
        f.write("// Generated by build_menu.py from MenuCatalog.xlsx - do not edit by hand.\n")
        f.write("window.MENU = " + json.dumps(out, ensure_ascii=False, indent=1) + ";\n")
    cnt = sum(len(g["items"]) if "items" in g else 1 for v in out.values() for g in v)
    print(f"\nDone: {cnt} items written to menu.js")
    print("Next: upload menu.js (and the images folder, if you added photos) to GitHub.")

if __name__ == "__main__": main()
