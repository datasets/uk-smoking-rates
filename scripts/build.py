#!/usr/bin/env python3
"""Smoking and vaping in Great Britain and England, from the Office for National Statistics (standard library only).

python3 scripts/build.py            fetch the newest workbook into archive/ and build data/
python3 scripts/build.py --offline  rebuild from archive/
"""
import csv, datetime, hashlib, json, re, sys, time, urllib.request, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent; RAW = ROOT / "archive" / "smoking.xlsx"
PAGE = "https://www.ons.gov.uk/peoplepopulationandcommunity/healthandsocialcare/drugusealcoholandsmoking/datasets/adultsmokinghabitsingreatbritain"
UA = {"User-Agent": "DataHub (+https://datahub.io)"}
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"; REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

def get(url):
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=120) as r: return r.read()
        except OSError:
            if i == 3: raise
            time.sleep(15 * (i + 1))

def fetch():
    """The dataset page lists the newest workbook first."""
    link = re.search(r'href="(/file\?uri=[^"]+\.xlsx)"', get(PAGE).decode("utf-8", "replace")); assert link, "no workbook on the ONS page"
    url = "https://www.ons.gov.uk" + link[1]; raw = get(url); assert raw[:2] == b"PK", "not a workbook"
    RAW.write_bytes(raw)
    (ROOT / "archive" / "sources.json").write_text(json.dumps({"page": PAGE, "url": url, "retrieved": datetime.date.today().isoformat(), "sha256": hashlib.sha256(raw).hexdigest()}, indent=2) + "\n")

def sheets(path):
    """{sheet name: rows of cell text}, standard library only."""
    z = zipfile.ZipFile(path); text = lambda e: "".join(t.text or "" for t in e.iter(N + "t"))
    shared = [text(s) for s in ET.fromstring(z.read("xl/sharedStrings.xml"))]
    rel = {r.get("Id"): r.get("Target").lstrip("/") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}; out = {}
    for s in ET.fromstring(z.read("xl/workbook.xml")).iter(N + "sheet"):
        t = rel[s.get(REL)]; rows = out[s.get("name")] = []
        for r in ET.fromstring(z.read(t if t.startswith("xl/") else "xl/" + t)).iter(N + "row"):
            row = []
            for c in r.iter(N + "c"):
                col = 0
                for ch in re.match("[A-Z]+", c.get("r"))[0]: col = col * 26 + ord(ch) - 64
                v = c.find(N + "v"); row += [""] * (col - len(row))
                row[col - 1] = re.sub(r"\s+", " ", text(c) if c.get("t") == "inlineStr" else "" if v is None else shared[int(v.text)] if c.get("t") == "s" else v.text or "").strip()
            rows.append(row)
    return out

def num(v):
    """A figure to one decimal place; blank where ONS prints a marker such as [x]."""
    if v == "" or re.fullmatch(r"\[\w+\]", v): return ""
    return f"{round(float(v), 1):g}" if float(v) < 1000 else str(round(float(v)))

def table(book, name, title):
    """(heading, rows) of a sheet. The heading row is the one after the last single-cell line."""
    rows = [r for r in book[name] if any(r)]; assert title in rows[0][0], (name, "is now", rows[0][0])
    i = next(i for i, r in enumerate(rows) if sum(map(bool, r)) > 3); head = [re.sub(r"\s*\[note \d+\]", "", c) for c in rows[i]]
    return head, [r + [""] * (len(head) - len(r)) for r in rows[i + 1:]]

def write(name, rows):
    with open(ROOT / "data" / name, "w", newline="", encoding="utf-8") as h: w = csv.DictWriter(h, list(rows[0]), lineterminator="\n"); w.writeheader(); w.writerows(rows)
    print(name, len(rows))

if "--offline" not in sys.argv: fetch()
book = sheets(RAW)
SEX = {"All persons": "All", "Male": "Men", "Female": "Women"}; AGE = {"All 16 and over": "16 and over"}
TABLES = [("Table_1", "who are current cigarette smokers", "smoke_percent"), ("Table_2", "never smoked", "never_smoked_percent"), ("Table_3", "smokers who have quit", "quit_percent"), ("Table_4", "Average daily cigarette", "cigarettes_a_day")]
out = {}
for sheet, title, name in TABLES:
    head, rows = table(book, sheet, title)
    assert head[:5] == ["Year", "Area code", "Area name", "Sex", "Age group"] and head[5] in ("Proportion (%)", "Average number of cigarettes") and head[6].startswith("Lower 95%") and head[7].startswith("Upper 95%"), head
    for r in rows:
        k = (r[2], int(r[0]), SEX[r[3]], AGE.get(r[4], r[4])); o = out.setdefault(k, dict(zip(("area", "year", "sex", "age"), k))); assert name not in o, ("repeated", k)
        o[name] = num(r[5])
        if name == "smoke_percent": o["smoke_percent_low"], o["smoke_percent_high"] = num(r[6]), num(r[7])
        if "Unreliable marker" in head: o[name + "_unreliable"] = "true" if r[head.index("Unreliable marker")] == "[u]" else "false"
for o in out.values():
    y = o["year"]; o["cigarettes_method"] = "adjusted" if y in (2018, 2019) else "modelled" if y in (2020, 2021) else "survey"
F = ["area", "year", "sex", "age", "smoke_percent", "smoke_percent_low", "smoke_percent_high", "never_smoked_percent", "quit_percent", "quit_percent_unreliable", "cigarettes_a_day", "cigarettes_a_day_unreliable", "cigarettes_method"]
smoking = [{f: o[f] for f in F} for k, o in sorted(out.items(), key=lambda x: (x[0][0] != "Great Britain", x[0][1:]))]
assert all(o["smoke_percent"] and 0 < float(o["smoke_percent"]) < 70 for o in smoking), "missing or odd share"
gb = {o["year"]: o["smoke_percent"] for o in smoking if (o["area"], o["sex"], o["age"]) == ("Great Britain", "All", "16 and over")}
assert gb[1974] == "45.6" and gb[2000] == "27" and max(gb) >= 2025, gb
write("smoking.csv", smoking)
head, rows = table(book, "Table_8", "E-cigarette use, by sex and age"); assert head[1:9] == ["Year", "Area code", "Area name", "Sex", "Age group", "E-cigarette use", "Proportion (%)", "Lower 95% confidence interval"], head
vape = {}
for r in rows:
    if r[6] == "Current e-cigarette user": k = (r[3], int(r[1]), SEX[r[4]], AGE.get(r[5], r[5])); assert k not in vape; vape[k] = (num(r[7]), num(r[8]), num(r[9]))
write("vaping.csv", [dict(zip(("area", "year", "sex", "age", "vape_percent", "vape_percent_low", "vape_percent_high"), k + v)) for k, v in sorted(vape.items(), key=lambda x: (x[0][0] != "Great Britain", x[0][1:]))])
both = [("Smoke", y, v) for y, v in gb.items()] + [("Vape", k[1], v[0]) for k, v in vape.items() if (k[0], *k[2:]) == ("Great Britain", "All", "16 and over")]
write("smoking-and-vaping.csv", [dict(zip(("habit", "year", "percent"), b)) for b in sorted(both)])
