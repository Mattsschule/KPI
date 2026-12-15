import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter as L

SRC = sys.argv[1]

# ---------- KPI-Berechnung (ungereinigte Rohdaten, Rechenwege laut Datenvorbereitung) ----------
x = pd.read_excel(SRC, sheet_name=None)
r, p, s, m = x["retailers"], x["products"], x["daily_sales"], x["methods"]
d = (s.merge(p[["Product number", "Product line", "Product", "Unit cost"]], on="Product number", how="left")
      .merge(r[["Retailer code", "Type", "Country"]], on="Retailer code", how="left")
      .merge(m, on="Order method code", how="left"))
d["Jahr"] = d.Date.dt.year
d["Monat"] = d.Date.dt.month
d["HJ"] = d.Jahr.astype(str) + "-H" + ((d.Monat > 6) + 1).astype(str)
d["Umsatz"] = d.Quantity * d["Unit sale price"]
d["Listenumsatz"] = d.Quantity * d["Unit price"]
d["Kosten"] = d.Quantity * d["Unit cost"]
d["Bruttogewinn"] = d.Umsatz - d.Kosten
d["Rabatt"] = d.Listenumsatz - d.Umsatz

U = d.Umsatz.sum()
k = {
    "umsatz": U,
    "marge": d.Bruttogewinn.sum() / U,
    "rabatt": d.Rabatt.sum() / d.Listenumsatz.sum(),
    "web": d.loc[d["Order method type"] == "Web", "Umsatz"].sum() / U,
    "menge": d.Quantity.sum(),
    "avgqty": d.Quantity.mean(),
    "bg": d.Bruttogewinn.sum(),
}
yr = d.groupby("Jahr").Umsatz.sum()
hj = d.groupby("HJ").Umsatz.sum()
k["yoy17"] = yr[2017] / yr[2016] - 1
k["h1yoy18"] = hj["2018-H1"] / hj["2017-H1"] - 1

monthly = d.groupby(d.Date.dt.to_period("M"))[["Umsatz", "Bruttogewinn"]].sum()
monthly.index = monthly.index.strftime("%Y-%m")

def grp(col):
    g = d.groupby(col)[["Umsatz", "Listenumsatz", "Bruttogewinn", "Rabatt", "Quantity"]].sum()
    g["Rabattquote"] = g.Rabatt / g.Listenumsatz
    g["Marge"] = g.Bruttogewinn / g.Umsatz
    g["Anteil"] = g.Umsatz / U
    return g

typ = grp("Type").sort_values("Umsatz", ascending=False)
typ_web = d[d["Order method type"] == "Web"].groupby("Type").Umsatz.sum() / d.groupby("Type").Umsatz.sum()
typ["WebAnteil"] = typ_web
line = grp("Product line").sort_values("Umsatz", ascending=False)
line["AvgQty"] = d.groupby("Product line").Quantity.mean()

art = d.groupby(["Product number", "Product", "Product line"])[["Umsatz", "Bruttogewinn"]].sum().reset_index()
art["Marge"] = art.Bruttogewinn / art.Umsatz
top5 = art.nlargest(5, "Umsatz")
flop5 = art.nsmallest(5, "Umsatz")
top20 = art.nlargest(20, "Umsatz")
u10, m10 = art.Umsatz.quantile(0.10), art.Marge.quantile(0.10)
flop10 = art[(art.Umsatz <= u10) | (art.Marge <= m10)].sort_values("Umsatz")

mq = d.groupby("Monat").Quantity.sum()
season = mq / (d.Quantity.sum() / 12)
full = d[d.Jahr.isin([2016, 2017])]
mq_full = full.groupby("Monat").Quantity.sum()
season_full = mq_full / (full.Quantity.sum() / 12)

top_c = d.groupby("Country").Umsatz.sum().nlargest(5).index
country_hj = (d[d.Country.isin(top_c)].pivot_table(index="Country", columns="HJ", values="Umsatz", aggfunc="sum")
              [["2017-H1", "2017-H2", "2018-H1"]].loc[top_c])
country_hj["Wachstum H1 18 vs H1 17"] = country_hj["2018-H1"] / country_hj["2017-H1"] - 1

chan = d.pivot_table(index="Jahr", columns="Order method type", values="Umsatz", aggfunc="sum").fillna(0)
chan_share = chan.div(chan.sum(axis=1), axis=0)
chan_order = ["Web", "E-mail", "Telephone", "Sales visit", "Mail", "Fax", "Special"]
chan_share = chan_share[[c for c in chan_order if c in chan_share.columns]]
avgqty_chan = d.groupby("Order method type").Quantity.mean().reindex(chan_share.columns)

# ---------- Styles ----------
NAVY, BLUE, LIGHT, GREY = "1F3A5F", "2E6DA4", "EAF1F8", "6B7280"
fill = lambda c: PatternFill("solid", fgColor=c)
thin = Side(style="thin", color="D0D7E2")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
EUR, PCT, INT, DEC = '#,##0 "€"', "0.0%", "#,##0", "#,##0.0"

wb = openpyxl.load_workbook(SRC)
for name in ["Dashboard_1_Management", "Dashboard_2_Vertrieb", "Dashboard_3_Produkt", "Datenqualitaet"]:
    if name in wb.sheetnames:
        del wb[name]

def setup(ws, title, subtitle):
    ws.sheet_view.showGridLines = False
    for c in range(1, 40):
        ws.column_dimensions[L(c)].width = 13
    ws.column_dimensions["A"].width = 2
    ws.merge_cells("B1:P1")
    ws["B1"] = title
    ws["B1"].font = Font(size=18, bold=True, color="FFFFFF")
    ws["B1"].fill = fill(NAVY)
    ws["B1"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.merge_cells("B2:P2")
    ws["B2"] = subtitle
    ws["B2"].font = Font(italic=True, color=GREY)

def card(ws, row, col, label, value, fmt, note=""):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 2)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 2)
    ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + 2)
    for rr in range(row, row + 3):
        for cc in range(col, col + 3):
            ws.cell(rr, cc).fill = fill(LIGHT)
            ws.cell(rr, cc).border = box
    a = ws.cell(row, col, label); a.font = Font(bold=True, color=GREY, size=9)
    v = ws.cell(row + 1, col, value); v.number_format = fmt; v.font = Font(bold=True, size=18, color=NAVY)
    n = ws.cell(row + 2, col, note); n.font = Font(size=8, color=GREY)
    for rr in range(row, row + 3):
        ws.cell(rr, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row + 1].height = 28

def section(ws, row, col, text, width=7):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + width - 1)
    c = ws.cell(row, col, text)
    c.font = Font(bold=True, color="FFFFFF"); c.fill = fill(BLUE)
    c.alignment = Alignment(indent=1)

def table(ws, row, col, headers, rows, fmts):
    """writes a table, returns (first_data_row, last_data_row)"""
    for j, h in enumerate(headers):
        c = ws.cell(row, col + j, h)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = fill(NAVY)
        c.alignment = Alignment(wrap_text=True, horizontal="center"); c.border = box
    for i, rv in enumerate(rows, start=1):
        for j, v in enumerate(rv):
            c = ws.cell(row + i, col + j, v)
            c.border = box
            if fmts[j]:
                c.number_format = fmts[j]
    return row + 1, row + len(rows)

def note(ws, row, text, col=2, width=15):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + width - 1)
    c = ws.cell(row, col, text)
    c.font = Font(size=9, italic=True, color=GREY)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row].height = 30

def bar(title, ws, cats, data_cols, r1, r2, ytitle, fmt=None, horizontal=False, stacked=False, w=17, h=8):
    ch = BarChart(); ch.type = "bar" if horizontal else "col"
    ch.title = title; ch.y_axis.title = ytitle; ch.width = w; ch.height = h
    if stacked:
        ch.grouping = "percentStacked"; ch.overlap = 100
    for c in data_cols:
        ch.add_data(Reference(ws, min_col=c, min_row=r1 - 1, max_row=r2), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats, min_row=r1, max_row=r2))
    if fmt:
        ch.y_axis.numFmt = fmt
    ch.y_axis.delete = False; ch.x_axis.delete = False
    return ch

def combo(title, ws, cats, bar_cols, line_cols, r1, r2, y1, y2, f1=None, f2=None, w=17, h=8):
    ch = bar(title, ws, cats, bar_cols, r1, r2, y1, f1, w=w, h=h)
    ln = LineChart()
    for c in line_cols:
        ln.add_data(Reference(ws, min_col=c, min_row=r1 - 1, max_row=r2), titles_from_data=True)
    ln.y_axis.axId = 200; ln.y_axis.title = y2; ln.y_axis.crosses = "max"; ln.y_axis.delete = False
    if f2:
        ln.y_axis.numFmt = f2
    for sr in ln.series:
        sr.marker.symbol = "circle"
    ch += ln
    return ch

def line_chart(title, ws, cats, cols, r1, r2, ytitle, fmt=None, w=17, h=8):
    ch = LineChart(); ch.title = title; ch.y_axis.title = ytitle; ch.width = w; ch.height = h
    for c in cols:
        ch.add_data(Reference(ws, min_col=c, min_row=r1 - 1, max_row=r2), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats, min_row=r1, max_row=r2))
    if fmt:
        ch.y_axis.numFmt = fmt
    ch.y_axis.delete = False; ch.x_axis.delete = False
    return ch

FILTER = "Filter (geplant): Jahr | Land | Produktlinie – in Google Sheets über Daten → Datenschnitt hinzufügen (in Excel als Slicer)."
DATA_NOTE = "Werte berechnet aus den UNGEREINIGTEN Rohdaten (Stand: Datenvorbereitung). Nach der Datenbereinigung neu berechnen – siehe Blatt 'Datenqualitaet'."
DC = 20  # Datenbereich (Diagrammquellen) ab Spalte T

def datahead(ws):
    ws.merge_cells(start_row=3, start_column=DC, end_row=3, end_column=DC + 6)
    c = ws.cell(3, DC, "Datenbasis für die Diagramme (berechnet aus daily_sales, products, retailers, methods)")
    c.font = Font(bold=True, color=NAVY)

# ======================= VORSCHLAG 1: Management-Übersicht (= Diagramm aus Datenvorbereitung) =======================
ws = wb.create_sheet("Dashboard_1_Management")
setup(ws, "Vorschlag 1 – Management-Übersicht (alle Abteilungen auf einen Blick)",
      "Layout 1:1 nach dem Konzept-Diagramm der Datenvorbereitung: Kopfbereich mit Filtern → KPI-Leiste → 4 Diagramme. " + DATA_NOTE)
note(ws, 3, FILTER)
section(ws, 4, 2, "KPI-Leiste", 15)
card(ws, 5, 2, "1 · Gesamtumsatz (Net)", k["umsatz"], EUR, f"YoY 2017 vs 2016: {k['yoy17']:+.1%}")
card(ws, 5, 6, "2 · Bruttomarge", k["marge"], PCT, "Ziel: stabil > 42,2 %")
card(ws, 5, 10, "3 · Rabattquote", k["rabatt"], PCT, "Σ Rabatt / Σ Listenumsatz")
card(ws, 5, 14, "Absatzmenge (Stück)", k["menge"], INT, "Σ Quantity")
card(ws, 9, 2, "4 · Web-Anteil am Umsatz", k["web"], PCT, "Ziel: ≥ 82,0 %")
card(ws, 9, 6, "5 · Umsatzanteil Outdoor Protection", line.loc["Outdoor Protection", "Anteil"], PCT, "Ziel: 3,0 % (Marge 60,1 %)")
card(ws, 9, 10, "7 · Saisonalitäts-Index Spitzenmonat", season.max(), PCT, f"Monat {season.idxmax()} (Wert > 100 % = Spitze)")
card(ws, 9, 14, "8 · Ø Bestellmenge / Position", k["avgqty"], DEC, "Stück je Bestellzeile")

datahead(ws)
r0 = 4
table(ws, r0, DC, ["Monat", "Umsatz", "Bruttogewinn"],
      [[i, v.Umsatz, v.Bruttogewinn] for i, v in monthly.iterrows()], [None, EUR, EUR])
m1, m2 = r0 + 1, r0 + len(monthly)
t0 = m2 + 3
t1, t2 = table(ws, t0, DC, ["Händlertyp", "Rabattquote", "Marge", "Web-Anteil"],
               [[i, v.Rabattquote, v.Marge, v.WebAnteil] for i, v in typ.iterrows()], [None, PCT, PCT, PCT])
l0 = t2 + 3
l1, l2 = table(ws, l0, DC, ["Produktlinie", "Marge", "Umsatzanteil"],
               [[i, v.Marge, v.Anteil] for i, v in line.sort_values("Marge").iterrows()], [None, PCT, PCT])
s0 = l2 + 3
s1, s2 = table(ws, s0, DC, ["Monat", "Absatzmenge", "Saisonalitäts-Index"],
               [[mo, mq[mo], season[mo]] for mo in range(1, 13)], [None, INT, PCT])

section(ws, 13, 2, "Umsatz & Bruttogewinn im Zeitverlauf (KPI 1 + 2)", 7)
ws.add_chart(line_chart("Monatlicher Umsatz & Bruttogewinn", ws, DC, [DC + 1, DC + 2], m1, m2, "€", EUR, w=15.5), "B14")
section(ws, 13, 10, "Rabattquote & Marge nach Händlertyp + Web-Anteil (KPI 3 + 4)", 7)
ws.add_chart(combo("Rabattquote & Marge nach Händlertyp", ws, DC, [DC + 1, DC + 2], [DC + 3], t1, t2,
                   "Rabatt / Marge", "Web-Anteil", PCT, PCT, w=15.5), "J14")
section(ws, 31, 2, "Marge nach Produktlinie (KPI 5)", 7)
ws.add_chart(bar("Bruttomarge & Umsatzanteil nach Produktlinie", ws, DC, [DC + 1, DC + 2], l1, l2, "%", PCT,
                 w=15.5), "B32")
section(ws, 31, 10, "Absatzmengen & Saisonalitäts-Index (KPI 7)", 7)
ws.add_chart(combo("Monatliche Absatzmenge & Saisonalitäts-Index", ws, DC, [DC + 1], [DC + 2], s1, s2,
                   "Stück", "Index", INT, "0%", w=15.5), "J32")
section(ws, 49, 2, "Top-/Flop-5-Artikel nach Umsatz (KPI 6)", 15)
table(ws, 50, 2, ["Top 5", "Produkt", "Linie", "Umsatz", "Marge"],
      [[int(v["Product number"]), v.Product, v["Product line"], v.Umsatz, v.Marge] for _, v in top5.iterrows()],
      [None, None, None, EUR, PCT])
table(ws, 50, 10, ["Flop 5", "Produkt", "Linie", "Umsatz", "Marge"],
      [[int(v["Product number"]), v.Product, v["Product line"], v.Umsatz, v.Marge] for _, v in flop5.iterrows()],
      [None, None, None, EUR, PCT])
for c in (3, 11):
    ws.column_dimensions[L(c)].width = 26
ws.column_dimensions[L(4)].width = 18; ws.column_dimensions[L(12)].width = 18

# ======================= VORSCHLAG 2: Vertrieb & Händler =======================
ws = wb.create_sheet("Dashboard_2_Vertrieb")
setup(ws, "Vorschlag 2 – Vertrieb, Märkte & Händler",
      "Fokus Vertriebsleitung: Umsatzwachstum, Ländermärkte, Rabatte je Händlertyp und Kanal-Umstellung aufs Web-Portal. " + DATA_NOTE)
note(ws, 3, FILTER + " Für Halbjahresvergleiche wird H1 verwendet, weil 2018 nur bis 20.07. vorliegt.")
section(ws, 4, 2, "KPI-Leiste Vertrieb", 15)
card(ws, 5, 2, "1 · Umsatz 2017", yr[2017], EUR, f"YoY vs 2016: {k['yoy17']:+.1%}")
card(ws, 5, 6, "1 · Wachstum H1 2018 vs H1 2017", k["h1yoy18"], PCT, "Ziel Top-5-Länder: +8 %")
card(ws, 5, 10, "3 · Rabattquote gesamt", k["rabatt"], PCT, "Ziel Warehouse/Golf: −1,5 PP")
card(ws, 5, 14, "4 · Web-Anteil am Umsatz", k["web"], PCT, "72,7 % → Ziel ≥ 82,0 %")
card(ws, 9, 2, "2 · Bruttomarge", k["marge"], PCT, "Ø 42,2 %")
card(ws, 9, 6, "Rabattquote Warehouse Store", typ.loc["Warehouse Store", "Rabattquote"], PCT,
     f"Marge {typ.loc['Warehouse Store', 'Marge']:.1%}")
card(ws, 9, 10, "Rabattquote Golf Shop", typ.loc["Golf Shop", "Rabattquote"], PCT,
     f"Marge {typ.loc['Golf Shop', 'Marge']:.1%}")
card(ws, 9, 14, "8 · Ø Bestellmenge / Position", k["avgqty"], DEC, "Stück je Bestellzeile")

datahead(ws)
y1, y2 = table(ws, 4, DC, ["Jahr", "Umsatz", "Wachstum YoY"],
               [[str(j), yr[j], (yr[j] / yr[j - 1] - 1) if j - 1 in yr.index else None] for j in yr.index],
               [None, EUR, PCT])
ws.cell(y2 + 1, DC, "Hinweis: 2015 ab 12.01., 2018 nur bis 20.07. → Jahres-YoY 2018 nicht vergleichbar").font = Font(size=8, italic=True, color=GREY)
c0 = y2 + 3
c1, c2 = table(ws, c0, DC, ["Land", "H1 2017", "H2 2017", "H1 2018", "Wachstum H1"],
               [[i, v["2017-H1"], v["2017-H2"], v["2018-H1"], v["Wachstum H1 18 vs H1 17"]] for i, v in country_hj.iterrows()],
               [None, EUR, EUR, EUR, PCT])
t0 = c2 + 3
t1, t2 = table(ws, t0, DC, ["Händlertyp", "Umsatz", "Rabattquote", "Marge", "Web-Anteil"],
               [[i, v.Umsatz, v.Rabattquote, v.Marge, v.WebAnteil] for i, v in typ.iterrows()],
               [None, EUR, PCT, PCT, PCT])
k0 = t2 + 3
k1, k2 = table(ws, k0, DC, ["Jahr"] + list(chan_share.columns),
               [[str(j)] + list(v) for j, v in chan_share.iterrows()], [None] + [PCT] * len(chan_share.columns))

section(ws, 13, 2, "Top-5-Ländermärkte – Halbjahresvergleich (KPI 1)", 7)
ws.add_chart(bar("Umsatz Top-5-Länder je Halbjahr", ws, DC, [DC + 1, DC + 2, DC + 3], c1, c2, "€", EUR, w=15.5), "B14")
section(ws, 13, 10, "Umsatz & Wachstum je Jahr (KPI 1)", 7)
ws.add_chart(combo("Jahresumsatz & YoY-Wachstum", ws, DC, [DC + 1], [DC + 2], y1, y2, "€", "YoY", EUR, PCT, w=15.5), "J14")
section(ws, 31, 2, "Rabattquote vs. Marge nach Händlertyp (KPI 2 + 3)", 7)
ws.add_chart(combo("Rabattquote (Balken) & Marge (Linie) je Händlertyp", ws, DC, [DC + 2], [DC + 3], t1, t2,
                   "Rabattquote", "Marge", PCT, PCT, w=15.5), "B32")
section(ws, 31, 10, "Kanalmix je Jahr – Web vs. manuelle Kanäle (KPI 4)", 7)
ws.add_chart(bar("Umsatzanteil je Bestellkanal", ws, DC, list(range(DC + 1, DC + 1 + len(chan_share.columns))),
                 k1, k2, "Anteil", "0%", stacked=True, w=15.5), "J32")
section(ws, 49, 2, "Händlertypen mit Handlungsbedarf (Rabatt > 5 % oder Web-Anteil < Gesamt)", 15)
flag = typ[(typ.Rabattquote > 0.05) | (typ.WebAnteil < k["web"])]
table(ws, 50, 2, ["Händlertyp", "Umsatz", "Rabattquote", "Marge", "Web-Anteil"],
      [[i, v.Umsatz, v.Rabattquote, v.Marge, v.WebAnteil] for i, v in flag.iterrows()], [None, EUR, PCT, PCT, PCT])
ws.column_dimensions["B"].width = 22; ws.column_dimensions["C"].width = 16

# ======================= VORSCHLAG 3: Produkt, Einkauf & Logistik =======================
ws = wb.create_sheet("Dashboard_3_Produkt")
setup(ws, "Vorschlag 3 – Produkt, Einkauf & Logistik",
      "Fokus Produktmanagement/Einkauf/Logistik: Sortiment, Top-/Flop-Artikel, Saisonalität und Bestellmengen. " + DATA_NOTE)
note(ws, 3, FILTER)
section(ws, 4, 2, "KPI-Leiste Produkt & Operations", 15)
card(ws, 5, 2, "5 · Marge Camping Equipment", line.loc["Camping Equipment", "Marge"], PCT, "Ziel: 39,0 %")
card(ws, 5, 6, "5 · Anteil Outdoor Protection", line.loc["Outdoor Protection", "Anteil"], PCT, "Ziel: 3,0 %")
card(ws, 5, 10, "6 · Flop-Kandidaten (untere 10 %)", len(flop10), INT, "Artikel mit Umsatz ODER Marge im unteren Dezil")
card(ws, 5, 14, "6 · Umsatzanteil Top-20-Artikel", top20.Umsatz.sum() / U, PCT, "von 274 Artikeln")
card(ws, 9, 2, "7 · Spitzenmonat (Index)", season.max(), PCT, f"Monat {season.idxmax()}")
card(ws, 9, 6, "7 · Schwächster Monat (Index)", season.min(), PCT, f"Monat {season.idxmin()}")
card(ws, 9, 10, "8 · Ø Bestellmenge / Position", k["avgqty"], DEC, "Ziel: Logistikkosten −5 %")
card(ws, 9, 14, "Absatzmenge gesamt", k["menge"], INT, "Stück")

datahead(ws)
l1, l2 = table(ws, 4, DC, ["Produktlinie", "Umsatz", "Bruttogewinn", "Marge", "Umsatzanteil", "Ø Menge/Position"],
               [[i, v.Umsatz, v.Bruttogewinn, v.Marge, v.Anteil, v.AvgQty] for i, v in line.iterrows()],
               [None, EUR, EUR, PCT, PCT, DEC])
s0 = l2 + 3
s1, s2 = table(ws, s0, DC, ["Monat", "Index (alle Daten)", "Index (nur 2016–2017)"],
               [[mo, season[mo], season_full[mo]] for mo in range(1, 13)], [None, PCT, PCT])
a0 = s2 + 3
a1, a2 = table(ws, a0, DC, ["Bestellkanal", "Ø Menge/Position"],
               [[i, v] for i, v in avgqty_chan.items()], [None, DEC])

section(ws, 13, 2, "Umsatz & Marge je Produktlinie (KPI 5)", 7)
ws.add_chart(combo("Umsatz (Balken) & Marge (Linie) je Produktlinie", ws, DC, [DC + 1], [DC + 3], l1, l2,
                   "€", "Marge", EUR, PCT, w=15.5), "B14")
section(ws, 13, 10, "Saisonalitäts-Index je Monat (KPI 7)", 7)
ws.add_chart(bar("Saisonalitäts-Index (100 % = Durchschnittsmonat)", ws, DC, [DC + 1, DC + 2], s1, s2, "Index", "0%", w=15.5), "J14")
section(ws, 31, 2, "Ø Bestellmenge je Produktlinie (KPI 8)", 7)
ws.add_chart(bar("Ø Stück pro Bestellposition je Produktlinie", ws, DC, [DC + 5], l1, l2, "Stück", INT, w=15.5), "B32")
section(ws, 31, 10, "Ø Bestellmenge je Bestellkanal (KPI 8)", 7)
ws.add_chart(bar("Ø Stück pro Bestellposition je Kanal", ws, DC, [DC + 1], a1, a2, "Stück", INT, w=15.5), "J32")
section(ws, 49, 2, "Top-20-Artikel nach Umsatz (KPI 6)", 7)
table(ws, 50, 2, ["Nr.", "Produkt", "Linie", "Umsatz", "Bruttogewinn", "Marge"],
      [[int(v["Product number"]), v.Product, v["Product line"], v.Umsatz, v.Bruttogewinn, v.Marge] for _, v in top20.iterrows()],
      [None, None, None, EUR, EUR, PCT])
section(ws, 49, 10, f"Auslistungs-Kandidaten: Umsatz ≤ {u10:,.0f} € oder Marge ≤ {m10:.1%} (KPI 6)", 7)
table(ws, 50, 10, ["Nr.", "Produkt", "Linie", "Umsatz", "Bruttogewinn", "Marge"],
      [[int(v["Product number"]), v.Product, v["Product line"], v.Umsatz, v.Bruttogewinn, v.Marge] for _, v in flop10.iterrows()],
      [None, None, None, EUR, EUR, PCT])
for c in (3, 11):
    ws.column_dimensions[L(c)].width = 30
for c in (4, 12):
    ws.column_dimensions[L(c)].width = 22

# ======================= Datenqualität (nicht bereinigt – nur Hinweise) =======================
ws = wb.create_sheet("Datenqualitaet")
setup(ws, "Datenqualität – Prüfhinweise vor der Bereinigung (noch NICHT bereinigt)",
      "Geprüft am Rohstand von GoExplore.xlsx. Diese Punkte beeinflussen die KPI-Werte in den 3 Dashboards.")
dups = int(s.duplicated().sum())
keydups = int(s.duplicated(subset=["Retailer code", "Product number", "Order method code", "Date"]).sum())
zero = int((s["Unit sale price"] <= 0).sum())
below = int((d["Unit sale price"] < d["Unit cost"]).sum())
listdiff = int((abs(s.merge(p[["Product number", "Unit price"]], on="Product number", suffixes=("", "_p"))
                     .eval("`Unit price` - `Unit price_p`")) > 0.01).sum())
q1, q3 = s.Quantity.quantile([.25, .75])
outl = int((s.Quantity > q3 + 3 * (q3 - q1)).sum())
no_sales = sorted(set(r.Type) - set(d.Type))
rows = [
    ["Hoch", "daily_sales", "Exakte Duplikate (alle 7 Spalten gleich)", dups, "KPI 1, 2, 3, 4, 6, 7, 8", "Duplikate prüfen und entfernen"],
    ["Hoch", "daily_sales", "Unit sale price = 0 (Unit price > 0)", zero, "KPI 1, 2, 3 (100 % Rabatt, negative Marge)", "Klären: Gratisware/Fehler → kennzeichnen oder ausschließen"],
    ["Hoch", "daily_sales", "Unvollständige Jahre: Daten 12.01.2015 – 20.07.2018", "2015/2018", "KPI 1 (YoY), KPI 7 (Monate 1–7 öfter gezählt)", "YoY nur über gleiche Zeiträume (H1) bzw. Saisonindex nur über volle Jahre"],
    ["Mittel", "daily_sales", "Gleiche Kombination Händler+Artikel+Kanal+Datum mehrfach", keydups, "KPI 8 (Ø Menge je Position)", "Prüfen, ob Teil-Lieferungen oder Duplikate; ggf. aggregieren"],
    ["Mittel", "daily_sales", "Unit sale price < Unit cost (Verkauf unter Einkaufspreis)", below, "KPI 2, 5, 6", "Plausibilisieren"],
    ["Mittel", "daily_sales", "Ausreißer Quantity (> Q3 + 3×IQR, max 12.980 Stk.)", outl, "KPI 7, 8", "Großaufträge prüfen; Median zusätzlich zum Mittelwert zeigen"],
    ["Mittel", "products", "Unit cost ist statisch (kein Datum), Unit price in daily_sales weicht vom Listenpreis ab", listdiff, "KPI 2, 5, 6 (COGS nur Näherung)", "Akzeptieren und dokumentieren oder Kosten je Jahr ergänzen"],
    ["Niedrig", "methods", "Codes 8–12 heißen alle 'Other'", 5, "KPI 4", "Zu einem Kanal zusammenfassen (aktuell ohne Umsätze)"],
    ["Niedrig", "retailers", f"Händlertyp ohne Umsätze: {', '.join(no_sales) or '–'}", len(no_sales), "KPI 3", "In Filtern/Diagrammen ausblenden oder erklären"],
    ["Niedrig", "alle Blätter", "Codes in openpyxl teils als Dezimalzahl (1201.0) gespeichert", "–", "SVERWEIS-Matches", "Als Ganzzahl formatieren, Datentyp vereinheitlichen"],
    ["Niedrig", "products", "Doppelte Produktnamen (verschiedene Farben/Nummern)", int(p.Product.duplicated().sum()), "KPI 6 (Lesbarkeit)", "In Top/Flop immer Product number + Farbe anzeigen"],
    ["OK", "alle Blätter", "Keine leeren Zellen, keine ungültigen Datumswerte, alle Codes in den Stammdaten vorhanden", 0, "–", "–"],
]
table(ws, 4, 2, ["Priorität", "Blatt", "Befund", "Anzahl Zeilen", "Betroffene KPIs", "Vorschlag Bereinigung"], rows,
      [None, None, None, INT, None, None])
for c, w in zip("BCDEFG", [10, 14, 62, 14, 40, 62]):
    ws.column_dimensions[c].width = w
for rr in range(5, 5 + len(rows)):
    for cc in range(2, 8):
        ws.cell(rr, cc).alignment = Alignment(wrap_text=True, vertical="top")

wb.save(SRC)
print("saved", wb.sheetnames)
print({kk: round(v, 4) for kk, v in k.items()}, "flop10", len(flop10), "u10", u10, "m10", m10)
