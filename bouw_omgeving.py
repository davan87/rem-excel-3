# -*- coding: utf-8 -*-
"""Bouwt de online remediëringsomgeving (index.html) + codelijst per klasgroep op basis van Nazicht-rapporten.
Gebruik: python bouw_omgeving.py template.html uitvoermap rapport1.xlsx=H302 rapport2.xlsx=H325-H378 ...
Codes worden bewaard in uitvoermap/codes.json, zodat ze gelijk blijven bij een nieuwe build."""
import sys, os, re, json, base64, hashlib, secrets
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

TEMPLATE, OUT = sys.argv[1], sys.argv[2]
BRONNEN = [x.rsplit("=", 1) for x in sys.argv[3:]]   # rapport.xlsx=KLAS
os.makedirs(OUT, exist_ok=True)
SALT = "remediering-excel-v1"
ITER = 150000
ALFABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"

CATALOGUS_VOLGORDE = ["A0", "A1", "A1b", "A2", "A3", "B1", "B2", "B3", "C0", "C1", "C2",
                      "D0", "D1", "D2", "E1", "E2", "F1", "F2", "F3", "F4", "F5"]
TOPIC_CRITS = {"A": ["Aantal fouten", "Gegevens snelheid", "Snelheid"], "B": ["Opmaak werkblad"],
               "C": ["Straftijd", "Snelheid"], "D": ["Negatieve straftijd"], "E": ["Afdrukstand", "Voettekst"],
               "F": ["Grafiek", "Gr. Werkblad", "Gr. X-as", "Gr. Y-as", "Gr. Laagste", "Gr. Afbeelding"]}

def oefeningen_voor(scores, maxen, fb):
    gemist = {c for c in scores if scores[c] < maxen[c] - 1e-9}
    ex = set()
    if "Aantal fouten" in gemist: ex |= {"A1", "A1b"}
    if "Gegevens snelheid" in gemist: ex |= {"A2"}
    if "Snelheid" in gemist:
        ex |= {"A3"}
        if "absoluut" in fb.get("Snelheid", "") or "$" in fb.get("Snelheid", ""):
            ex |= {"C0", "C1"}
    if "Straftijd" in gemist: ex |= {"C0", "C1", "C2"}
    if "Opmaak werkblad" in gemist:
        ex |= {"B1", "B2"}
        if "smal" in fb.get("Opmaak werkblad", ""): ex |= {"B3"}
    if "Negatieve straftijd" in gemist: ex |= {"D0", "D1", "D2"}
    if "Afdrukstand" in gemist: ex |= {"E1"}
    if "Voettekst" in gemist: ex |= {"E2"}
    if {"Grafiek", "Gr. Werkblad"} & gemist: ex |= {"F1"}
    if "Gr. X-as" in gemist: ex |= {"F2"}
    if "Gr. Y-as" in gemist: ex |= {"F3"}
    if "Gr. Laagste" in gemist: ex |= {"F4"}
    if "Gr. Afbeelding" in gemist: ex |= {"F5"}
    if any(e.startswith("A") for e in ex): ex.add("A0")
    return [e for e in CATALOGUS_VOLGORDE if e in ex], gemist

def schoon(t):
    t = re.sub(r"^\d+/\d+ deelaspecten correct:\s*", "", t).replace("let op: ", "").replace("_x0009_", "")
    return t[:1].upper() + t[1:]

# ---------- rapporten
NAAMFIX = {"H302ROHA": "Roha", "Juliette.xlsb": "Juliette", "Kaitlyn 2": "Kaitlyn", "DocquierTheophile": "Theophile Docquier",
           "Dania ElHilali": "Dania El Hilali", "Lanse Van Deun 2": "Lanse Van Deun"}
leerlingen = []
for RAPPORT, KLAS in BRONNEN:
    wb = openpyxl.load_workbook(RAPPORT)
    rows = list(wb["Cijfers"].iter_rows(values_only=True))
    crits = []
    for j, h in enumerate(rows[0][1:20], start=1):
        m = re.match(r"(.+) \(([\d.]+)\)", h); crits.append((j, m.group(1), float(m.group(2))))
    for r in rows[1:]:
        if not r[0]: continue
        ruw = re.sub(r"^Agility [Ww]edstrijd\s*", "", r[0]).strip()
        naam = NAAMFIX.get(ruw, ruw); naam = naam[:1].upper() + naam[1:]
        scores = {c: (r[j] or 0) for j, c, mx in crits}; maxen = {c: mx for j, c, mx in crits}
        fb = {}
        for lijn in (r[22] or "").split("\n"):
            m = re.match(r"•\s*([^:]+):\s*(.*)", lijn.strip())
            if m: fb[m.group(1).strip()] = m.group(2).strip()
        ex, gemist = oefeningen_voor(scores, maxen, fb)
        feedback = {}
        for t, cl in TOPIC_CRITS.items():
            lijnen = []
            for c in cl:
                if c in gemist and fb.get(c):
                    sch = schoon(fb[c])
                    if sch not in lijnen: lijnen.append(sch)
            if lijnen and any(e.startswith(t) for e in ex): feedback[t] = lijnen
        leerlingen.append(dict(naam=naam, klas=KLAS, ex=ex, fb=feedback, totaal=round(sum(scores.values()), 2)))

# demo-account voor de leerkracht: alle oefeningen
leerlingen.append(dict(naam="Leerkracht (demo)", klas="demo", ex=list(CATALOGUS_VOLGORDE), demo=True,
                       fb={"A": ["Voorbeeld: hier staat de feedback uit het nazichtrapport."]}, totaal=None))

# ---------- codes (stabiel)
codepad = os.path.join(OUT, "codes.json")
codes = json.load(open(codepad, encoding="utf-8")) if os.path.exists(codepad) else {}
# oude sleutels (alleen naam, eerste versie = H302) omzetten naar "klas|naam"
for k in [k for k in codes if "|" not in k]:
    codes["demo|" + k if k == "Leerkracht (demo)" else "H302|" + k] = codes.pop(k)
gebruikt = set(codes.values())
for L in leerlingen:
    sleutel = L["klas"] + "|" + L["naam"]
    if sleutel not in codes:
        while True:
            c = "".join(secrets.choice(ALFABET) for _ in range(6))
            if c not in gebruikt: break
        codes[sleutel] = c; gebruikt.add(c)
    L["code"] = codes[sleutel]
json.dump(codes, open(codepad, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

# ---------- versleutelen
def b64(b): return base64.b64encode(b).decode()
data = {}
for L in leerlingen:
    code = L["code"]
    ident = hashlib.sha256(("id|" + code).encode()).hexdigest()[:20]
    key = hashlib.pbkdf2_hmac("sha256", code.encode(), SALT.encode(), ITER, 32)
    iv = secrets.token_bytes(12)
    payload = json.dumps({"naam": L["naam"], "klas": L["klas"] if not L.get("demo") else "Demo", "ex": L["ex"], "fb": L["fb"], "demo": bool(L.get("demo"))},
                         ensure_ascii=False).encode()
    data[ident] = {"iv": b64(iv), "ct": b64(AESGCM(key).encrypt(iv, payload, None))}

html = open(TEMPLATE, encoding="utf-8").read()
html = html.replace("/*__DATA__*/null", json.dumps({"salt": SALT, "iter": ITER, "users": data}))
open(os.path.join(OUT, "index.html"), "w", encoding="utf-8").write(html)

# ---------- codelijst voor de leerkracht
NAMEN = {"A": "Juiste functie of formule", "B": "Rijen en kolommen invoegen", "C": "Absolute celverwijzing ($)",
         "D": "Voorwaardelijke opmaak", "E": "Afdrukstand en kop-/voettekst", "F": "Grafieken opmaken en aanpassen"}
demo = [L for L in leerlingen if L.get("demo")]
for KLAS in dict.fromkeys(k for _, k in BRONNEN):
    deze = [L for L in leerlingen if L["klas"] == KLAS] + demo
    wbo = openpyxl.Workbook(); ws = wbo.active; ws.title = "Codes"
    hdr = ["Leerling", "Code", "Toets /15"] + [NAMEN[t] for t in "ABCDEF"] + ["# oefeningen", "Oefeningen"]
    thin = Side(style="thin", color="BFBFBF"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(hdr, 1):
        c = ws.cell(1, j, h); c.font = Font(name="Arial", bold=True, color="FFFFFF"); c.fill = PatternFill("solid", start_color="217346")
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center"); c.border = box
    ws.row_dimensions[1].height = 45
    for i, L in enumerate(sorted(deze, key=lambda x: (x.get("demo", False), x["naam"].lower())), 2):
        vals = [L["naam"], L["code"][:3] + "-" + L["code"][3:], L["totaal"]]
        for t in "ABCDEF":
            n = sum(1 for e in L["ex"] if e.startswith(t)); vals.append(n if n else "")
        vals += [len(L["ex"]), ", ".join(L["ex"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v); c.font = Font(name="Arial", bold=(j == 2), size=11); c.border = box
            if j > 2: c.alignment = Alignment(horizontal="center")
            if 4 <= j <= 9 and v: c.fill = PatternFill("solid", start_color="F8CBAD")
    for col, w in zip("ABCDEFGHIJK", [20, 11, 9, 13, 13, 13, 13, 13, 13, 11, 48]):
        ws.column_dimensions[col].width = w
    ws.cell(len(deze) + 3, 1, "Getallen per onderdeel = aantal oefeningen. De demo-code toont alle oefeningen (voor jezelf).").font = Font(name="Arial", italic=True, size=10)
    ws.freeze_panes = "C2"
    # kaartjes om uit te knippen
    k = wbo.create_sheet("Kaartjes")
    k.column_dimensions["A"].width = 42; k.column_dimensions["B"].width = 4; k.column_dimensions["C"].width = 42
    dashed = Side(style="dashed", color="7F7F7F"); dbox = Border(left=dashed, right=dashed, top=dashed, bottom=dashed)
    ll = [L for L in deze if not L.get("demo")]
    for idx, L in enumerate(sorted(ll, key=lambda x: x["naam"].lower())):
        r = (idx // 2) * 4 + 1; col = 1 if idx % 2 == 0 else 3
        txt = [(f"Remediëring Excel – {L['naam']}", Font(name="Arial", bold=True, size=12)),
               (f"Jouw code:  {L['code'][:3]}-{L['code'][3:]}", Font(name="Consolas", bold=True, size=16)),
               ("Surf naar de link van je leerkracht en log in met deze code.", Font(name="Arial", size=9, italic=True))]
        for d, (t, f) in enumerate(txt):
            c = k.cell(r + d, col, t); c.font = f; c.border = dbox; c.alignment = Alignment(vertical="center")
        k.row_dimensions[r + 1].height = 26
    wbo.save(os.path.join(OUT, f"Codes remediëring {KLAS} (leerkracht).xlsx"))
for L in leerlingen:
    print(f"{L['klas']:<10} {L['naam']:<22} {L['code']}  {L['ex']}")
