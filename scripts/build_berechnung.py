"""Adds helper columns (formulas) to daily_sales and a 'Berechnung' sheet with variable inputs.
usage: build2.py <workbook.xlsx>"""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

SRC = sys.argv[1]
wb = openpyxl.load_workbook(SRC)
ds, pr, rt, me = wb["daily_sales"], wb["products"], wb["retailers"], wb["methods"]
N = ds.max_row  # last data row (149258)

# ---------------- 1) Hilfsspalten in daily_sales (wie in der Datenvorbereitung, + P = Land) ----------------
helpers = {
    "H": ("Jahr", "=YEAR(D{r})"),
    "I": ("Monat", "=MONTH(D{r})"),
    "J": ("Unit cost", "=VLOOKUP(B{r},products!$A$2:$H$275,7,FALSE)"),
    "K": ("Umsatz (Net)", "=E{r}*G{r}"),
    "L": ("Listenumsatz", "=E{r}*F{r}"),
    "M": ("Kosten (COGS)", "=E{r}*J{r}"),
    "N": ("Bruttogewinn", "=K{r}-M{r}"),
    "O": ("Rabattbetrag", "=L{r}-K{r}"),
    "P": ("Land", "=VLOOKUP(A{r},retailers!$A$2:$D$563,4,FALSE)"),
    "Q": ("Händlertyp", "=VLOOKUP(A{r},retailers!$A$2:$D$563,3,FALSE)"),
    "R": ("Produktlinie", "=VLOOKUP(B{r},products!$A$2:$H$275,2,FALSE)"),
    "S": ("Bestellkanal", "=VLOOKUP(C{r},methods!$A$2:$B$13,2,FALSE)"),
}
hfill = PatternFill("solid", fgColor="DDEBF7")
for col, (title, f) in helpers.items():
    c = ds[f"{col}1"]
    c.value = title
    c.font = Font(bold=True)
    c.fill = hfill
    for r in range(2, N + 1):
        ds[f"{col}{r}"] = f.format(r=r)
    ds.column_dimensions[col].width = 14
for col in "KLMNO":
    for r in range(2, N + 1):
        ds[f"{col}{r}"].number_format = "#,##0.00"
ds.freeze_panes = "A2"


def rng(col):
    return f"daily_sales!${col}$2:${col}${N}"


# ---------------- 2) Blatt "Berechnung" ----------------
if "Berechnung" in wb.sheetnames:
    del wb["Berechnung"]
ws = wb.create_sheet("Berechnung", index=wb.sheetnames.index("Dashboard_1_Management"))
ws.sheet_view.showGridLines = False

NAVY, BLUE, GREY = "1F3A5F", "2E6DA4", "6B7280"
INPUT = PatternFill("solid", fgColor="FFF2CC")
CALC = PatternFill("solid", fgColor="EAF1F8")
thin = Side(style="thin", color="D0D7E2")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR, PCT, INT, DEC = '#,##0 "€"', "0.0%", "#,##0", "#,##0.0"
for col, w in zip("ABCDEFGHIJKLMN", [2, 38, 18, 62, 3, 30, 16, 16, 16, 16, 16, 16, 16, 16]):
    ws.column_dimensions[col].width = w


def head(row, text, sub=None):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    c = ws.cell(row, 2, text)
    c.font = Font(bold=True, color="FFFFFF", size=12)
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = Alignment(indent=1)
    if sub:
        ws.merge_cells(start_row=row + 1, start_column=2, end_row=row + 1, end_column=4)
        s = ws.cell(row + 1, 2, sub)
        s.font = Font(italic=True, color=GREY, size=9)
        s.alignment = Alignment(wrap_text=True)
        ws.row_dimensions[row + 1].height = 28


def line(row, label, value, fmt=None, how="", inp=False):
    a = ws.cell(row, 2, label)
    v = ws.cell(row, 3, value)
    h = ws.cell(row, 4, how)
    for c in (a, v, h):
        c.border = box
    v.fill = INPUT if inp else CALC
    v.font = Font(bold=True, color="9C5700" if inp else NAVY)
    if fmt:
        v.number_format = fmt
    h.font = Font(size=9, color=GREY)
    h.alignment = Alignment(wrap_text=True, vertical="center")
    return f"$C${row}"


def thead(row, col, headers):
    for j, t in enumerate(headers):
        c = ws.cell(row, col + j, t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(wrap_text=True, horizontal="center")
        c.border = box


def tcell(row, col, value, fmt=None):
    c = ws.cell(row, col, value)
    c.border = box
    if fmt:
        c.number_format = fmt
    return c


ws.merge_cells("B1:N1")
ws["B1"] = "Berechnung – Mathematik hinter den 8 KPIs (live, mit variablen Eingaben)"
ws["B1"].font = Font(size=18, bold=True, color="FFFFFF")
ws["B1"].fill = PatternFill("solid", fgColor=NAVY)
ws.row_dimensions[1].height = 32
ws.merge_cells("B2:N2")
ws["B2"] = ("Gelbe Zellen = Eingaben (Dropdown/Zahl). Blaue Zellen = Formeln. Datenbasis: Hilfsspalten H–S in daily_sales "
            "(Formeln laut Datenvorbereitung). Rohdaten sind NOCH NICHT bereinigt – siehe Blatt 'Datenqualitaet'.")
ws["B2"].font = Font(italic=True, color=GREY)
ws["B2"].alignment = Alignment(wrap_text=True)
ws.row_dimensions[2].height = 30

# ---- Listen für Dropdowns (Spalte F ab Zeile 4, rechts neben dem Eingabeblock) ----
countries = sorted({rt.cell(r, 4).value for r in range(2, rt.max_row + 1)})
lines = sorted({pr.cell(r, 2).value for r in range(2, pr.max_row + 1)})
types = sorted({rt.cell(r, 3).value for r in range(2, rt.max_row + 1)})
channels = ["Web", "E-mail", "Telephone", "Sales visit", "Mail", "Fax", "Special", "Other"]

# ---- 1. Eingaben ----
head(4, "1 · Eingaben (variabel)", "Filter wirken auf alle Kennzahlen in Abschnitt 2–5. 'Alle' = kein Filter. "
     "Für faire Jahresvergleiche 'Monate bis' = 6 setzen (2018 endet am 20.07.).")
r = 6
IN = {}
IN["jahr"] = line(r, "Filter Jahr", "Alle", None, "Alle | 2015 | 2016 | 2017 | 2018", True); r += 1
IN["land"] = line(r, "Filter Land", "Alle", None, "Dropdown: 21 Länder", True); r += 1
IN["linie"] = line(r, "Filter Produktlinie", "Alle", None, "Dropdown: 5 Produktlinien", True); r += 1
IN["typ"] = line(r, "Filter Händlertyp", "Alle", None, "Dropdown: 8 Händlertypen", True); r += 1
IN["mon"] = line(r, "Zeitraum: Monat 1 bis …", 12, None, "12 = ganzes Jahr, 6 = erstes Halbjahr (H1)", True); r += 1
IN["bj"] = line(r, "Berichtsjahr (für YoY)", 2017, None, "Jahr, das bewertet wird", True); r += 1
IN["vj"] = line(r, "Vergleichsjahr (für YoY)", 2016, None, "Basisjahr des Vergleichs", True); r += 1
IN["kanal"] = line(r, "Kanal für Kanal-Anteil (KPI 4)", "Web", None, "Dropdown: Bestellkanal", True); r += 1
IN["z_wachs"] = line(r, "Ziel Umsatzwachstum", 0.08, PCT, "Fragestellung KPI 1: +8 %", True); r += 1
IN["z_marge"] = line(r, "Ziel Bruttomarge (Untergrenze)", 0.422, PCT, "Fragestellung KPI 2: historischer Schnitt 42,2 %", True); r += 1
IN["z_rabatt"] = line(r, "Ziel Rabattsenkung (Prozentpunkte)", 0.015, PCT, "Fragestellung KPI 3: −1,5 PP", True); r += 1
IN["z_web"] = line(r, "Ziel Kanal-Anteil", 0.82, PCT, "Fragestellung KPI 4: Web ≥ 82,0 %", True); r += 1
IN["flop"] = line(r, "Flop-Grenze (Perzentil)", 0.10, PCT, "KPI 6: untere 10 % bei Umsatz ODER Marge", True); r += 1
IN["topn"] = line(r, "Top-N Artikel", 20, INT, "KPI 6: Budget-Umschichtung in Top-20", True); r += 1
IN["s_von"] = line(r, "Saisonindex: Basisjahr von", 2016, None, "KPI 7: nur volle Jahre empfohlen (2016–2017)", True); r += 1
IN["s_bis"] = line(r, "Saisonindex: Basisjahr bis", 2017, None, "", True); r += 1
last_input = r - 1

# Dropdown-Listen
lc = 6  # column F
ws.cell(4, lc, "Listen (für Dropdowns)").font = Font(bold=True, color=GREY)
lists = {"Jahr": ["Alle", 2015, 2016, 2017, 2018], "Land": ["Alle"] + countries,
         "Produktlinie": ["Alle"] + lines, "Händlertyp": ["Alle"] + types, "Kanal": channels}
list_ranges = {}
for j, (name, vals) in enumerate(lists.items()):
    col = lc + j
    ws.cell(5, col, name).font = Font(bold=True, color=GREY, size=9)
    for i, v in enumerate(vals):
        ws.cell(6 + i, col, v).font = Font(size=9, color=GREY)
    L = openpyxl.utils.get_column_letter(col)
    list_ranges[name] = f"${L}$6:${L}${5 + len(vals)}"
for key, lname in [("jahr", "Jahr"), ("land", "Land"), ("linie", "Produktlinie"), ("typ", "Händlertyp"), ("kanal", "Kanal")]:
    dv = DataValidation(type="list", formula1=list_ranges[lname], allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(IN[key].replace("$", ""))
for key, lo, hi in [("mon", 1, 12), ("topn", 1, 274)]:
    dv = DataValidation(type="whole", operator="between", formula1=str(lo), formula2=str(hi),
                        showErrorMessage=True, error=f"Bitte eine ganze Zahl von {lo} bis {hi} eingeben.")
    ws.add_data_validation(dv)
    dv.add(IN[key].replace("$", ""))
for key in ["bj", "vj", "s_von", "s_bis"]:
    dv = DataValidation(type="whole", operator="between", formula1="2015", formula2="2018",
                        showErrorMessage=True, error="Daten liegen nur für 2015–2018 vor.")
    ws.add_data_validation(dv)
    dv.add(IN[key].replace("$", ""))
for key in ["z_wachs", "z_marge", "z_rabatt", "z_web", "flop"]:
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                        showErrorMessage=True, error="Bitte als Prozentwert zwischen 0 % und 100 % eingeben.")
    ws.add_data_validation(dv)
    dv.add(IN[key].replace("$", ""))

# Kriterien-Zellen (technisch): "Alle" -> "<>" (= jede nicht-leere Zelle)
r = last_input + 2
head(r, "Technische Filterkriterien (nicht ändern)", "Übersetzt die Eingaben in SUMIFS/COUNTIFS-Kriterien. "
     "'<>' bedeutet 'nicht leer' und wirkt damit wie 'kein Filter'.")
r += 2
CR = {}
CR["jahr"] = line(r, "Kriterium Jahr", f'=IF({IN["jahr"]}="Alle","<>",VALUE({IN["jahr"]}&""))', None, "Spalte H (Jahr)"); r += 1
CR["land"] = line(r, "Kriterium Land", f'=IF({IN["land"]}="Alle","<>",{IN["land"]})', None, "Spalte P (Land)"); r += 1
CR["linie"] = line(r, "Kriterium Produktlinie", f'=IF({IN["linie"]}="Alle","<>",{IN["linie"]})', None, "Spalte R (Produktlinie)"); r += 1
CR["typ"] = line(r, "Kriterium Händlertyp", f'=IF({IN["typ"]}="Alle","<>",{IN["typ"]})', None, "Spalte Q (Händlertyp)"); r += 1
CR["mon"] = line(r, "Kriterium Monat", f'="<="&{IN["mon"]}', None, "Spalte I (Monat)"); r += 1


def F(year=True, month=True, line_=True, typ=True, land=True):
    """filter part of a SUMIFS/COUNTIFS (leading comma included)"""
    parts = []
    if year:
        parts.append(f'{rng("H")},{CR["jahr"]}')
    if month:
        parts.append(f'{rng("I")},{CR["mon"]}')
    if land:
        parts.append(f'{rng("P")},{CR["land"]}')
    if line_:
        parts.append(f'{rng("R")},{CR["linie"]}')
    if typ:
        parts.append(f'{rng("Q")},{CR["typ"]}')
    return "," + ",".join(parts)


def S(col, extra="", **kw):
    return f"SUMIFS({rng(col)}{extra}{F(**kw)})"


# ---- 2. Basisgrößen ----
r += 1
head(r, "2 · Basisgrößen (gefiltert)", "Alle KPIs werden aus diesen Summen gebildet – Quoten immer aggregiert dividieren, "
     "niemals Zeilenprozente mitteln.")
r += 2
B = {}
B["u"] = line(r, "Σ Umsatz (Net)", "=" + S("K"), EUR, "Σ Quantity × Unit sale price (Spalte K)"); r += 1
B["lu"] = line(r, "Σ Listenumsatz", "=" + S("L"), EUR, "Σ Quantity × Unit price (Spalte L)"); r += 1
B["k"] = line(r, "Σ Kosten (COGS)", "=" + S("M"), EUR, "Σ Quantity × Unit cost (Spalte M)"); r += 1
B["bg"] = line(r, "Σ Bruttogewinn", "=" + S("N"), EUR, "Σ Umsatz − Σ Kosten (Spalte N)"); r += 1
B["rb"] = line(r, "Σ Rabattbetrag", "=" + S("O"), EUR, "Σ Listenumsatz − Σ Umsatz (Spalte O)"); r += 1
B["q"] = line(r, "Σ Absatzmenge (Stück)", "=" + S("E"), INT, "Σ Quantity (Spalte E)"); r += 1
B["n"] = line(r, "Anzahl Bestellpositionen", f"=COUNTIFS({F()[1:]})", INT, "Anzahl Zeilen in daily_sales"); r += 1

# ---- 3. KPIs ----
r += 1
head(r, "3 · Die 8 KPIs", "Spalte D zeigt den Rechenweg. Abweichungen zum Ziel: positiv = Ziel erreicht/übertroffen.")
r += 2
K = {}
K["u"] = line(r, "KPI 1 · Gesamtumsatz (Net)", f"={B['u']}", EUR, "Σ Umsatz (aus Abschnitt 2)"); r += 1
yb = line(r, "     Umsatz Berichtsjahr (Monat 1 bis X)", f'=SUMIFS({rng("K")},{rng("H")},{IN["bj"]}{F(year=False)})', EUR,
          "Jahresfilter wird hier durch Berichtsjahr ersetzt"); r += 1
yv = line(r, "     Umsatz Vergleichsjahr (Monat 1 bis X)", f'=SUMIFS({rng("K")},{rng("H")},{IN["vj"]}{F(year=False)})', EUR,
          "gleicher Zeitraum im Vergleichsjahr"); r += 1
K["yoy"] = line(r, "KPI 1 · Wachstum (YoY %)", f"=IFERROR(({yb}-{yv})/{yv},\"\")", PCT,
                "(Umsatz Berichtsjahr − Umsatz Vergleichsjahr) / Umsatz Vergleichsjahr"); r += 1
line(r, "     Abweichung zum Wachstumsziel", f'=IFERROR({K["yoy"]}-{IN["z_wachs"]},"")', PCT, "YoY − Ziel"); r += 1
K["m"] = line(r, "KPI 2 · Bruttomarge (%)", f'=IFERROR({B["bg"]}/{B["u"]},"")', PCT, "Σ Bruttogewinn / Σ Umsatz"); r += 1
K["m_d"] = line(r, "     Abweichung zur Zielmarge", f'=IFERROR({K["m"]}-{IN["z_marge"]},"")', PCT, "Marge − Ziel (in Prozentpunkten)"); r += 1
K["r"] = line(r, "KPI 3 · Rabattquote (%)", f'=IFERROR({B["rb"]}/{B["lu"]},"")', PCT, "Σ Rabattbetrag / Σ Listenumsatz"); r += 1
line(r, "     Zielquote nach Senkung", f'=IFERROR(MAX(0,{K["r"]}-{IN["z_rabatt"]}),"")', PCT, "Rabattquote − Ziel-PP"); r += 1
line(r, "     Umsatzeffekt bei Zielquote", f'=IFERROR({B["lu"]}*MIN({IN["z_rabatt"]},{K["r"]}),"")', EUR,
     "Σ Listenumsatz × gesenkte PP = zusätzlicher Umsatz bei gleicher Menge (Annahme: keine Mengenverluste)"); r += 1
K["web"] = line(r, "KPI 4 · Kanal-Anteil (%)", f'=IFERROR(SUMIFS({rng("K")},{rng("S")},{IN["kanal"]}{F()})/{B["u"]},"")', PCT,
                "Σ Umsatz (Kanal = Eingabe) / Σ Umsatz"); r += 1
line(r, "     Lücke zum Ziel-Anteil", f'=IFERROR({K["web"]}-{IN["z_web"]},"")', PCT, "Anteil − Ziel"); r += 1
line(r, "     Umsatz, der umgestellt werden müsste", f'=IFERROR(MAX(0,{IN["z_web"]}-{K["web"]})*{B["u"]},"")', EUR,
     "(Ziel − Anteil) × Σ Umsatz"); r += 1
kpi5_row = r
line(r, "KPI 5 · Umsatzanteil & Marge je Produktlinie", "→ Tabelle 4b", None, "Σ Umsatz (Linie) / Σ Umsatz  und  Σ Bruttogewinn (Linie) / Σ Umsatz (Linie)"); r += 1
kpi6_row = r
line(r, "KPI 6 · Umsatz & Bruttogewinn je Artikel", "→ Tabelle 5", None, "Gruppierung je Product number; Top-N und Flop-Perzentil aus Eingaben"); r += 1
kpi7_row = r
line(r, "KPI 7 · Saisonalitäts-Index", "→ Tabelle 4d", None, "Σ Menge (Monat) / (Σ Menge Basisjahre / 12)  – > 100 % = Spitzenmonat"); r += 1
K["avg"] = line(r, "KPI 8 · Ø Bestellmenge pro Position", f'=IFERROR({B["q"]}/{B["n"]},"")', DEC, "Σ Quantity / Anzahl Bestellpositionen"); r += 1

# Bedingte Formatierung für Abweichungen
green = PatternFill("solid", fgColor="C6EFCE")
red = PatternFill("solid", fgColor="FFC7CE")

# ---- 4. Aufschlüsselungen ----
r += 1
head(r, "4 · Aufschlüsselungen", "Gleiche Filter wie oben (der jeweils aufgeschlüsselte Filter wird ignoriert).")
r += 2

# 4a Händlertyp
ws.cell(r, 2, "4a · KPI 3 + 4 je Händlertyp").font = Font(bold=True, color=NAVY); r += 1
hdr = ["Händlertyp", "Σ Umsatz", "Σ Listenumsatz", "Σ Rabatt", "Rabattquote", "Marge", "Kanal-Anteil", "Zielquote (−PP)"]
thead(r, 2, hdr); t0 = r + 1
for i, t in enumerate(types):
    rr = r + 1 + i
    tcell(rr, 2, t)
    crit = f',{rng("Q")},$B${rr}'
    tcell(rr, 3, f"=SUMIFS({rng('K')}{crit}{F(typ=False)})", EUR)
    tcell(rr, 4, f"=SUMIFS({rng('L')}{crit}{F(typ=False)})", EUR)
    tcell(rr, 5, f"=SUMIFS({rng('O')}{crit}{F(typ=False)})", EUR)
    tcell(rr, 6, f'=IFERROR(E{rr}/D{rr},"")', PCT)
    tcell(rr, 7, f'=IFERROR(SUMIFS({rng("N")}{crit}{F(typ=False)})/C{rr},"")', PCT)
    tcell(rr, 8, f'=IFERROR(SUMIFS({rng("K")}{crit},{rng("S")},{IN["kanal"]}{F(typ=False)})/C{rr},"")', PCT)
    tcell(rr, 9, f'=IFERROR(MAX(0,F{rr}-{IN["z_rabatt"]}),"")', PCT)
t1 = r + len(types)
ws.conditional_formatting.add(f"F{t0}:F{t1}", CellIsRule(operator="greaterThan", formula=[f"{K['r']}"], fill=red))
ws.conditional_formatting.add(f"G{t0}:G{t1}", CellIsRule(operator="lessThan", formula=[IN["z_marge"]], fill=red))
r = t1 + 2

# 4b Produktlinie
ws.cell(r, 2, "4b · KPI 5 + 8 je Produktlinie").font = Font(bold=True, color=NAVY); r += 1
thead(r, 2, ["Produktlinie", "Σ Umsatz", "Umsatzanteil", "Σ Bruttogewinn", "Marge", "Σ Menge", "Positionen", "Ø Menge/Position"])
p0 = r + 1
for i, ln in enumerate(lines):
    rr = r + 1 + i
    tcell(rr, 2, ln)
    crit = f',{rng("R")},$B${rr}'
    tcell(rr, 3, f"=SUMIFS({rng('K')}{crit}{F(line_=False)})", EUR)
    tcell(rr, 4, f'=IFERROR(C{rr}/SUM($C${p0}:$C${p0 + len(lines) - 1}),"")', PCT)
    tcell(rr, 5, f"=SUMIFS({rng('N')}{crit}{F(line_=False)})", EUR)
    tcell(rr, 6, f'=IFERROR(E{rr}/C{rr},"")', PCT)
    tcell(rr, 7, f"=SUMIFS({rng('E')}{crit}{F(line_=False)})", INT)
    tcell(rr, 8, f"=COUNTIFS({crit[1:]}{F(line_=False)})", INT)
    tcell(rr, 9, f'=IFERROR(G{rr}/H{rr},"")', DEC)
p1 = r + len(lines)
ws.conditional_formatting.add(f"F{p0}:F{p1}", CellIsRule(operator="lessThan", formula=[IN["z_marge"]], fill=red))
ws.conditional_formatting.add(f"F{p0}:F{p1}", CellIsRule(operator="greaterThanOrEqual", formula=[IN["z_marge"]], fill=green))
ws.cell(kpi5_row, 3).value = f"→ Zeile {p0}"
r = p1 + 2

# 4c Kanal
ws.cell(r, 2, "4c · KPI 4 + 8 je Bestellkanal").font = Font(bold=True, color=NAVY); r += 1
thead(r, 2, ["Bestellkanal", "Σ Umsatz", "Umsatzanteil", "Σ Menge", "Positionen", "Ø Menge/Position"])
c0 = r + 1
for i, ch in enumerate(channels):
    rr = r + 1 + i
    tcell(rr, 2, ch)
    crit = f',{rng("S")},$B${rr}'
    tcell(rr, 3, f"=SUMIFS({rng('K')}{crit}{F()})", EUR)
    tcell(rr, 4, f'=IFERROR(C{rr}/{B["u"]},"")', PCT)
    tcell(rr, 5, f"=SUMIFS({rng('E')}{crit}{F()})", INT)
    tcell(rr, 6, f"=COUNTIFS({crit[1:]}{F()})", INT)
    tcell(rr, 7, f'=IFERROR(E{rr}/F{rr},"")', DEC)
r = r + len(channels) + 2

# 4d Saison
ws.cell(r, 2, "4d · KPI 7 Saisonalitäts-Index (Basisjahre aus Eingabe, ohne Jahres-/Monatsfilter)").font = Font(bold=True, color=NAVY); r += 1
thead(r, 2, ["Monat", "Σ Menge Basisjahre", "Saisonalitäts-Index", "Σ Umsatz Basisjahre", "Spitzenmonat?"])
s0 = r + 1
season_f = (f',{rng("H")},">="&{IN["s_von"]},{rng("H")},"<="&{IN["s_bis"]}' + F(year=False, month=False))
for mo in range(1, 13):
    rr = r + mo
    tcell(rr, 2, mo)
    tcell(rr, 3, f'=SUMIFS({rng("E")},{rng("I")},$B${rr}{season_f})', INT)
    tcell(rr, 4, f'=IFERROR(C{rr}/(SUM($C${s0}:$C${s0 + 11})/12),"")', "0%")
    tcell(rr, 5, f'=SUMIFS({rng("K")},{rng("I")},$B${rr}{season_f})', EUR)
    tcell(rr, 6, f'=IF(D{rr}="","",IF(D{rr}>1,"Spitze",IF(D{rr}<0.9,"schwach","normal")))')
s1 = s0 + 11
ws.conditional_formatting.add(f"D{s0}:D{s1}", CellIsRule(operator="greaterThan", formula=["1"], fill=green))
ws.conditional_formatting.add(f"D{s0}:D{s1}", CellIsRule(operator="lessThan", formula=["0.9"], fill=red))
ws.cell(kpi7_row, 3).value = f"→ Zeile {s0}"
r = s1 + 2

# ---- 5. Artikel (KPI 6) ----
head(r, "5 · KPI 6 – Artikel-Ranking (Top-N / Flop-Perzentil)",
     "Flop = Umsatz ODER Marge im unteren Perzentil (Eingabe). Artikel ohne Umsatz im Filter bleiben leer.")
r += 2
summ = r
line(r, "Grenze Umsatz (Perzentil)", "", EUR, "PERCENTILE(Umsatz aller Artikel mit Umsatz; Flop-Grenze)"); r += 1
line(r, "Grenze Marge (Perzentil)", "", PCT, "PERCENTILE(Marge aller Artikel mit Umsatz; Flop-Grenze)"); r += 1
line(r, "Anzahl Flop-Kandidaten", "", INT, "Anzahl Artikel mit Flop = 'JA'"); r += 1
line(r, "Umsatzanteil Top-N", "", PCT, "Σ Umsatz (Rang ≤ N) / Σ Umsatz"); r += 1
line(r, "Umsatzanteil Flop-Kandidaten", "", PCT, "Σ Umsatz (Flop) / Σ Umsatz  → frei werdendes Budget"); r += 2
ws.cell(kpi6_row, 3).value = f"→ Zeile {summ}"
thead(r, 2, ["Product number", "Produkt", "Produktlinie", "Σ Umsatz", "Σ Bruttogewinn", "Marge", "Rang Umsatz", "Top-N?", "Flop?", "Umsatz >0 (Hilfsspalte)"])
a0 = r + 1
prods = [[pr.cell(i, 1).value, pr.cell(i, 4).value, pr.cell(i, 2).value, pr.cell(i, 6).value] for i in range(2, pr.max_row + 1)]
a1 = a0 + len(prods) - 1
for i, (nr, name, ln, color) in enumerate(prods):
    rr = a0 + i
    tcell(rr, 2, int(nr))
    tcell(rr, 3, f"{name} ({color})")
    tcell(rr, 4, ln)
    crit = f',{rng("B")},$B${rr}'
    tcell(rr, 5, f"=SUMIFS({rng('K')}{crit}{F()})", EUR)
    tcell(rr, 6, f"=SUMIFS({rng('N')}{crit}{F()})", EUR)
    tcell(rr, 7, f'=IF(E{rr}=0,"",F{rr}/E{rr})', PCT)
    tcell(rr, 8, f'=IF(E{rr}=0,"",RANK(E{rr},$E${a0}:$E${a1},0))', INT)
    tcell(rr, 9, f'=IF(H{rr}="","",IF(H{rr}<={IN["topn"]},"JA",""))')
    tcell(rr, 10, f'=IF(E{rr}=0,"",IF(OR(E{rr}<=$C${summ},G{rr}<=$C${summ + 1}),"JA",""))')
    tcell(rr, 11, f'=IF(E{rr}=0,"",E{rr})', EUR).font = Font(size=9, color=GREY)
ws.cell(summ, 3).value = f'=IFERROR(PERCENTILE($K${a0}:$K${a1},{IN["flop"]}),"")'
ws.cell(summ + 1, 3).value = f'=IFERROR(PERCENTILE($G${a0}:$G${a1},{IN["flop"]}),"")'
ws.cell(summ + 2, 3).value = f'=COUNTIF($J${a0}:$J${a1},"JA")'
ws.cell(summ + 3, 3).value = f'=IFERROR(SUMIFS($E${a0}:$E${a1},$I${a0}:$I${a1},"JA")/SUM($E${a0}:$E${a1}),"")'
ws.cell(summ + 4, 3).value = f'=IFERROR(SUMIFS($E${a0}:$E${a1},$J${a0}:$J${a1},"JA")/SUM($E${a0}:$E${a1}),"")'
ws.conditional_formatting.add(f"I{a0}:I{a1}", CellIsRule(operator="equal", formula=['"JA"'], fill=green))
ws.conditional_formatting.add(f"J{a0}:J{a1}", CellIsRule(operator="equal", formula=['"JA"'], fill=red))

# Abweichungs-Zellen einfärben (Ziel erreicht = grün)
for cell in [K["m_d"]]:
    a = cell.replace("$", "")
    ws.conditional_formatting.add(a, CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=green))
    ws.conditional_formatting.add(a, CellIsRule(operator="lessThan", formula=["0"], fill=red))

ws.freeze_panes = "A4"
wb.calculation.fullCalcOnLoad = True
wb.save(SRC)
print("ok", wb.sheetnames, "array formula row", summ, "articles", a0, a1)
