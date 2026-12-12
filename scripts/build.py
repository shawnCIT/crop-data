"""Check crops_california.xlsx and publish dist/crops_california.json, .csv and fao_comparison.md.

    python scripts/build.py            (run from the repository folder)

If any check fails nothing is written and the script exits 1 with the rows to fix,
so the published table stays as it was.
"""
import csv, datetime as dt, json, os, re, sys
from collections import Counter
import openpyxl

XLSX, REF, OUT = "crops_california.xlsx", "reference_fao56_2025.xlsx", "dist"
GROUPS = ["Tree and vine", "Single-harvest annual", "Perennial, single Kc", "Multi-cut perennial"]
HEAD = {"crop id": "id", "crop": "crop", "group": "group", "show on map": "show", "dwr codes": "codes", "map note": "map_note",
        "planting / leafout": "start", "end of initial stage": "end_ini", "start of mid-season": "mid",
        "start of late season": "late", "end of season": "end", "kc initial": "kc_ini", "kc mid": "kc_mid",
        "kc end": "kc_end", "kc dormant": "kc_dormant", "age factors": "age_factors", "root depth by leaf": "root_by_leaf_in", "initial root depth": "root_ini_in", "max root depth": "root_max_in",
        "p (fao-56)": "p", "mad": "mad",
        "days with no irrigation before harvest": "dry_days", "days at low kc after cutting": "cut_low_days",
        "days from cutting to full cover": "cut_full_days", "days kc falls before cutting": "cut_fall_days",
        "days to dry after irrigation": "cut_dry_days", "hay on field after cutting": "hay_days", "fao-56 ref": "fao_ref", "source": "source", "notes": "notes"}
VALUE_KEYS = ["id", "crop", "group", "show", "codes", "map_note", "start", "end_ini", "mid", "late", "end", "kc_ini", "kc_mid",
              "kc_end", "kc_dormant", "root_ini_in", "root_max_in", "p", "mad", "age_factors", "root_by_leaf_in", "dry_days", "cut_low_days", "cut_full_days",
              "cut_fall_days", "cut_dry_days", "hay_days", "fao_ref", "source", "notes"]

def mmdd(v):
    if v in (None, ""): return None
    if isinstance(v, (dt.date, dt.datetime)): return f"{v.month:02d}-{v.day:02d}"
    m = re.fullmatch(r"\s*(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*", str(v))
    if not m: raise ValueError(f"'{v}' is not a month-day date like 04-15")
    mo, d = int(m.group(1)), int(m.group(2))
    try: dt.date(2001, mo, d)
    except ValueError: raise ValueError(f"'{v}' is not a real month-day date")
    return f"{mo:02d}-{d:02d}"

def doy(s): return dt.date(2001, int(s[:2]), int(s[3:])).timetuple().tm_yday

def num(v, name, lo, hi, required=True):
    if v in (None, ""):
        if required: raise ValueError(f"{name} is missing")
        return None
    try: x = float(v)
    except (TypeError, ValueError): raise ValueError(f"{name} '{v}' is not a number")
    if not lo <= x <= hi: raise ValueError(f"{name} {x} is outside {lo}–{hi}")
    return round(x, 3)

def num_list(v, name, lo, hi):
    """'0.30, 0.50, 0.85, 1.0' -> [0.3, 0.5, 0.85, 1.0]; blank -> None"""
    if v in (None, ""): return None
    if isinstance(v, (int, float)): v = str(v)
    out = []
    for part in re.split(r"[,;\s]+", str(v).strip()):
        if not part: continue
        try: x = float(part)
        except ValueError: raise ValueError(f"{name}: '{part}' is not a number (separate values with commas)")
        if not lo <= x <= hi: raise ValueError(f"{name}: {x} is outside {lo}–{hi}")
        out.append(round(x, 3))
    if len(out) > 20: raise ValueError(f"{name}: at most 20 values")
    return out or None

def key_of(h):
    h = str(h or "").strip().lower()
    # longest matching prefix wins ("crop id" before "crop")
    best = max((k for k in HEAD if h.startswith(k)), key=len, default=None)
    return HEAD[best] if best else None

def read_reference():
    ref = {}
    if not os.path.exists(REF): return ref
    wb = openpyxl.load_workbook(REF, read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        hdr = next(rows, None)
        if not hdr or hdr[0] != "Ref ID": continue
        for r in rows:
            if r[0]: ref[r[0]] = dict(zip(hdr, r))
    return ref

def read_version(wb, errors):
    if "Version" not in wb.sheetnames:
        errors.append("the Version sheet is missing"); return None
    last = None
    for n, r in enumerate(wb["Version"].iter_rows(min_row=2, values_only=True), 2):
        if not r or r[0] in (None, "") or not re.fullmatch(r"\d+\.\d+\.\d+", str(r[0]).strip()): continue
        v = tuple(int(x) for x in str(r[0]).strip().split("."))
        d = r[1]
        if isinstance(d, dt.datetime): d = d.date()
        if not isinstance(d, dt.date):
            try: d = dt.date.fromisoformat(str(d).strip())
            except ValueError: errors.append(f"Version row {n}: date '{r[1]}' should look like 2027-03-15"); continue
        if last and v <= last["v"]: errors.append(f"Version row {n}: {r[0]} is not higher than {'.'.join(map(str, last['v']))}")
        last = {"v": v, "version": str(r[0]).strip(), "date": d.isoformat(), "change": str(r[3] or "").strip()}
    if not last: errors.append("the Version sheet has no version line (e.g. 1.0.0 | 2026-12-12 | ... )")
    return last

def main():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    errors = []
    ver = read_version(wb, errors)
    rows = list(wb["Crops"].iter_rows(values_only=True))
    keys = [key_of(h) for h in rows[0]]
    missing = {"id", "crop", "group", "show", "codes", "start", "mid", "end", "kc_ini", "kc_mid", "kc_end", "root_max_in"} - set(keys)
    if missing: sys.exit(f"{XLSX}: the Crops sheet is missing columns: {', '.join(sorted(missing))}")
    ref = read_reference()
    crops, claims = [], []
    for n, r in enumerate(rows[1:], 2):
        v = {k: x for k, x in zip(keys, r) if k}
        if not any(x not in (None, "") for x in v.values()): continue
        name = str(v.get("crop") or "").strip()
        try:
            cid = str(v.get("id") or "").strip()
            if not re.fullmatch(r"[A-Z][A-Z0-9_]{1,23}", cid): raise ValueError(f"Crop ID '{cid}' should be 2–24 capitals, digits or _ (e.g. TOM_PROC)")
            if not name: raise ValueError("Crop name is missing")
            g = str(v.get("group") or "").strip()
            if g not in GROUPS: raise ValueError(f"Group '{g}' must be one of: {', '.join(GROUPS)}")
            show = str(v.get("show") or "Yes").strip().lower()
            if show not in ("yes", "no"): raise ValueError("Show on map must be Yes or No")
            c = {"id": cid, "crop": name, "group": g, "show": show == "yes"}
            for k in ("start", "end_ini", "mid", "late", "end"):
                try: c[k] = mmdd(v.get(k))
                except ValueError as e: raise ValueError(f"{k.replace('_', ' ')}: {e}")
            for k in ("start", "mid", "end"):
                if not c[k]: raise ValueError(f"{k} date is missing")
            annual = g == "Single-harvest annual"
            if annual and not c["end_ini"]: raise ValueError("End of initial stage is needed for an annual crop")
            if not annual: c["end_ini"] = None
            seq = [c[k] for k in ("start", "end_ini", "mid", "late", "end") if c[k]]
            prev, span = doy(seq[0]), 0
            for s in seq[1:]:
                d = doy(s); span += (d - prev) % 365; prev = d
            if span <= 0 or span > 365: raise ValueError(f"stage dates {' → '.join(seq)} do not run forward within one year")
            c["kc_ini"] = num(v.get("kc_ini"), "Kc initial", 0, 1.6)
            c["kc_mid"] = num(v.get("kc_mid"), "Kc mid", 0, 1.6)
            c["kc_end"] = num(v.get("kc_end"), "Kc end", 0, 1.6)
            c["kc_dormant"] = num(v.get("kc_dormant"), "Kc dormant season", 0, 1.6, required=False)
            if c["kc_dormant"] is not None and annual: raise ValueError("Kc dormant season is only for trees, vines and perennials")
            c["root_max_in"] = num(v.get("root_max_in"), "Max root depth", 1, 240)
            c["root_ini_in"] = num(v.get("root_ini_in"), "Initial root depth", 0, 240, required=annual)
            if c["root_ini_in"] is None: c["root_ini_in"] = c["root_max_in"]
            c["p"] = num(v.get("p"), "p", 0.05, 0.95, required=False)
            c["mad"] = num(v.get("mad"), "MAD", 0.05, 0.95, required=False)
            if c["p"] is None and c["mad"] is None: raise ValueError("give MAD (or p)")
            for k, lab in (("dry_days", "Days with no irrigation before harvest"), ("cut_low_days", "Days at low Kc after cutting"),
                           ("cut_full_days", "Days from cutting to full cover"), ("cut_fall_days", "Days Kc falls before cutting"),
                           ("cut_dry_days", "Days to dry before cutting"), ("hay_days", "Hay on field after cutting")):
                x = num(v.get(k), lab, 0, 120, required=False)
                c[k] = int(x) if x is not None and x == int(x) else x
            c["age_factors"] = num_list(v.get("age_factors"), "Age factors by leaf", 0.01, 1.0)
            if c["age_factors"]:
                if g != "Tree and vine": raise ValueError("Age factors by leaf are only for trees and vines")
                if any(b < a for a, b in zip(c["age_factors"], c["age_factors"][1:])): raise ValueError("Age factors by leaf should not decrease from one leaf year to the next")
                if c["age_factors"][-1] != 1.0: raise ValueError("Age factors by leaf should end with 1.0 (the first mature leaf year)")
            c["root_by_leaf_in"] = num_list(v.get("root_by_leaf_in"), "Root depth by leaf", 1, 240)
            if c["root_by_leaf_in"] and g != "Tree and vine": raise ValueError("Root depth by leaf is only for trees and vines")
            if g == "Multi-cut perennial" and None in (c["cut_low_days"], c["cut_full_days"], c["cut_fall_days"]):
                raise ValueError("a multi-cut perennial needs days at low Kc, days to full cover and days Kc falls")
            codes = []
            for part in str(v.get("codes") or "").split(","):
                part = part.strip().upper()
                if not part: continue
                m = re.fullmatch(r"([A-Z]{1,2}\d{0,2})(?:\s+AFTER\s+([A-Z]{1,2}\d{0,2}))?", part)
                if not m: raise ValueError(f"DWR code '{part}' should look like D12, or F16 after G")
                codes.append({"code": m.group(1), "after": m.group(2)} if m.group(2) else {"code": m.group(1)})
                claims.append((part, name))
            c["codes"] = codes
            fr = str(v.get("fao_ref") or "").strip() or None
            if fr and ref and fr not in ref: raise ValueError(f"FAO-56 ref '{fr}' is not a Ref ID in {REF}")
            c["fao_ref"] = fr
            for k in ("map_note", "source", "notes"): c[k] = str(v.get(k) or "").strip() or None
            crops.append(c)
        except ValueError as e:
            errors.append(f"Crops row {n} ({name or 'no name'}): {e}")
    for what, key in (("crop names", "crop"), ("Crop IDs", "id")):
        dup = [k for k, n in Counter(c[key] for c in crops).items() if n > 1]
        if dup: errors.append(f"{what} used twice: " + ", ".join(dup))
    seen = {}
    for code, name in claims:
        if code in seen and seen[code] != name: errors.append(f"DWR code {code} is claimed by both '{seen[code]}' and '{name}'")
        seen.setdefault(code, name)
    # version must change when the values change
    old_path = os.path.join(OUT, "crops_california.json")
    if ver and os.path.exists(old_path):
        old = json.load(open(old_path))
        # compare only the fields the previous table already had: a new column (added together with this
        # script) is not a change of crop values and needs no new version on its own
        def same_values(a_list, b_list):
            if len(a_list) != len(b_list): return False
            return all(all(a.get(k) == b.get(k) for k in a) for a, b in zip(a_list, b_list))
        if not same_values(old.get("crops", []), crops) and old.get("version") == ver["version"]:
            errors.append(f"crop values changed but the version is still {ver['version']}: add a line to the Version sheet")
        old_ids = {c["id"]: c["crop"] for c in old.get("crops", [])}
        gone = sorted(set(old_ids) - {c["id"] for c in crops})
        if gone: print("Note: Crop IDs removed since the last version:", ", ".join(gone), "(Checkbooks using them will no longer find them)")
    lookups = build_lookups(errors)
    if errors:
        print("Nothing was published. Fix these and upload the file again:")
        for e in errors: print("  -", e)
        sys.exit(1)

    os.makedirs(OUT, exist_ok=True)
    doc = {"version": ver["version"], "date": ver["date"], "change": ver["change"],
           "source": "https://github.com/shawnCIT/crop-data", "crops": crops}
    json.dump(doc, open(old_path, "w"), indent=1, ensure_ascii=False)
    with open(os.path.join(OUT, "crops_california.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(VALUE_KEYS)
        for c in crops:
            row = dict(c, age_factors=", ".join(f"{x:g}" for x in c["age_factors"] or []) or None,
                       root_by_leaf_in=", ".join(f"{x:g}" for x in c["root_by_leaf_in"] or []) or None, codes=", ".join(x["code"] + (f" after {x['after']}" if x.get("after") else "") for x in c["codes"]),
                       show="Yes" if c["show"] else "No")
            w.writerow(["" if row.get(k) is None else row[k] for k in VALUE_KEYS])
    write_comparison(crops, ref, ver)
    print(f"{XLSX} OK: version {ver['version']} ({ver['date']}), {len(crops)} crops "
          f"({sum(c['show'] for c in crops)} shown on the map), {len(seen)} DWR codes")
    for lk in lookups:
        json.dump(lk["doc"], open(os.path.join(OUT, lk["out"] + ".json"), "w"), indent=1, ensure_ascii=False)
        with open(os.path.join(OUT, lk["out"] + ".csv"), "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f); keys = [k for k, *_ in lk["fields"]]; w.writerow(keys)
            for r in lk["doc"][lk["list"]]: w.writerow(["" if r.get(k) is None else r[k] for k in keys])
        print(f"{lk['file']} OK: version {lk['doc']['version']} ({lk['doc']['date']}), {len(lk['doc'][lk['list']])} rows")

# ---------------- irrigation systems and soil textures ----------------
# field, header start (lower case), kind, low, high, required
LOOKUPS = [
    {"file": "irrigation_systems.xlsx", "sheet": "Systems", "out": "irrigation_systems", "list": "systems", "name": "system",
     "fields": [("id", "system id", "id", None, None, True), ("system", "irrigation system", "text", None, None, True),
                ("eff", "application efficiency", "num", 0.3, 1.0, True), ("eff_low", "efficiency range, low", "num", 0.3, 1.0, False),
                ("eff_high", "efficiency range, high", "num", 0.3, 1.0, False), ("wetted_pct", "typical wetted area", "num", 5, 100, True),
                ("max_days", "max days between", "num", 1, 60, True), ("source", "source", "text", None, None, False),
                ("notes", "notes", "text", None, None, False)]},
    {"file": "soil_textures.xlsx", "sheet": "Textures", "out": "soil_textures", "list": "textures", "name": "texture",
     "fields": [("id", "texture id", "id", None, None, True), ("texture", "soil texture", "text", None, None, True),
                ("sat", "saturation", "num", 1, 70, False), ("fc", "field capacity", "num", 1, 70, True),
                ("pwp", "permanent wilting point", "num", 0.5, 70, True), ("aw_in_ft", "available water", "calc", None, None, False),
                ("source", "source", "text", None, None, False), ("notes", "notes", "text", None, None, False)]},
]

def build_lookups(errors):
    out = []
    for L in LOOKUPS:
        if not os.path.exists(L["file"]): continue
        wb = openpyxl.load_workbook(L["file"], data_only=True)
        n0 = len(errors)
        ver = read_version(wb, errors)
        errors[n0:] = [f"{L['file']}: {e}" for e in errors[n0:]]
        rows = list(wb[L["sheet"]].iter_rows(values_only=True))
        hdr = [str(h or "").strip().lower() for h in rows[0]]
        col = {}
        for k, start, *_ in L["fields"]:
            j = next((i for i, h in enumerate(hdr) if h.startswith(start)), None)
            if j is None and k != "aw_in_ft": errors.append(f"{L['file']}: column '{start}…' is missing"); continue
            col[k] = j
        if any(e.startswith(L["file"]) and "missing" in e for e in errors): continue
        items = []
        for n, r in enumerate(rows[1:], 2):
            if not any(x not in (None, "") for i, x in enumerate(r) if i != col.get("aw_in_ft")): continue
            item, where = {}, f"{L['file']} row {n} ({r[col[L['name']]] or 'no name'})"
            try:
                for k, start, kind, lo, hi, req in L["fields"]:
                    if kind == "calc": continue
                    v = r[col[k]] if col.get(k) is not None else None
                    if kind == "id":
                        v = str(v or "").strip()
                        if not re.fullmatch(r"[A-Z][A-Z0-9_]{1,23}", v): raise ValueError(f"ID '{v}' should be 2–24 capitals, digits or _")
                    elif kind == "text":
                        v = str(v).strip() if v not in (None, "") else None
                        if req and not v: raise ValueError(f"{start} is missing")
                    else:
                        v = num(v, start.capitalize(), lo, hi, required=req)
                        if v is not None and k in ("wetted_pct", "max_days") and v == int(v): v = int(v)
                    item[k] = v
                if L["out"] == "irrigation_systems":
                    if item["eff_low"] is not None and item["eff_high"] is not None and item["eff_low"] > item["eff_high"]:
                        raise ValueError("efficiency range low is above high")
                else:
                    if item["pwp"] >= item["fc"]: raise ValueError("wilting point must be below field capacity")
                    if item["sat"] is not None and item["sat"] < item["fc"]: raise ValueError("saturation must be at least field capacity")
                    item["aw_in_ft"] = round((item["fc"] - item["pwp"]) / 100 * 12, 3)
                items.append(item)
            except ValueError as e:
                errors.append(f"{where}: {e}")
        for key in ("id", L["name"]):
            dup = [k for k, c in Counter(i.get(key) for i in items).items() if c > 1 and k]
            if dup: errors.append(f"{L['file']}: used twice: " + ", ".join(map(str, dup)))
        if not ver: continue
        old_path = os.path.join(OUT, L["out"] + ".json")
        if os.path.exists(old_path):
            old = json.load(open(old_path))
            same = len(old.get(L["list"], [])) == len(items) and all(all(a.get(k) == b.get(k) for k in a) for a, b in zip(old.get(L["list"], []), items))
            if not same and old.get("version") == ver["version"]:
                errors.append(f"{L['file']}: values changed but the version is still {ver['version']}: add a line to the Version sheet")
        doc = {"version": ver["version"], "date": ver["date"], "change": ver["change"],
               "source": "https://github.com/shawnCIT/crop-data", L["list"]: items}
        out.append(dict(L, doc=doc))
    return out

def fnum(x):
    try: return float(str(x).replace(" ", ""))
    except (TypeError, ValueError): return None

def write_comparison(crops, ref, ver):
    L = [f"# California crop table vs FAO-56 (2025)", "",
         f"Version {ver['version']} ({ver['date']}). Generated by scripts/build.py — do not edit.", "",
         "FAO Kc values are for the standard sub-humid climate (RHmin ≈ 45 %, u2 ≈ 2 m/s) and are not climate-adjusted here.",
         "Δ = California − FAO. Rows where any |Δ Kc| ≥ 0.15 are marked ⚠.", "",
         "| Crop ID | Crop | FAO ref | FAO crop / condition | Kc ini CA / FAO | Kc mid CA / FAO | Kc end CA / FAO | |",
         "|---|---|---|---|---|---|---|---|"]
    def cell(a, b):
        if b is None: return f"{a:.2f} / –"
        return f"{a:.2f} / {b:.2f} ({a - b:+.2f})"
    none = []
    for c in crops:
        r = ref.get(c["fao_ref"]) if c["fao_ref"] else None
        if not r: none.append(c["crop"]); continue
        f = [fnum(r.get("Kc ini")), fnum(r.get("Kc mid")), fnum(r.get("Kc end"))]
        ca = [c["kc_ini"], c["kc_mid"], c["kc_end"]]
        flag = "⚠" if any(b is not None and abs(a - b) >= 0.15 for a, b in zip(ca, f)) else ""
        cond = (r.get("Crop") or "") + (f" — {r['Variant / condition']}" if r.get("Variant / condition") else "")
        L.append(f"| {c['id']} | {c['crop']} | {c['fao_ref']} (p. {r.get('Page')}) | {cond.replace('|', '/')} | "
                 + " | ".join(cell(a, b) for a, b in zip(ca, f)) + f" | {flag} |")
    if none: L += ["", "No FAO-56 row linked: " + ", ".join(none)]
    open(os.path.join(OUT, "fao_comparison.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")

if __name__ == "__main__":
    main()
