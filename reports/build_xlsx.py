"""Builder del foglio di calcolo settimanale – mercato immobiliare Mestre/Venezia.
Uso: python3 reports/build_xlsx.py <output.xlsx>
Ogni mercoledì: aggiornare D, i dati delle sezioni e aggiungere una riga in STORICO (valori congelati).
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

out = sys.argv[1]
wb = Workbook()
H = Font(bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="1F3A5F")
INP = PatternFill("solid", fgColor="FFF4CC"); NEW = PatternFill("solid", fgColor="E3F2E8"); T = Font(bold=True, size=14)


def hdr(ws, row, vals):
    for i, v in enumerate(vals, 1):
        c = ws.cell(row=row, column=i, value=v); c.font = H; c.fill = HF
        c.alignment = Alignment(wrap_text=True, vertical="center")


def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = x


D = "2026-12-16"
PREV = "2026-12-09"
S = {  # fonti
 "IMM": "https://www.immobiliare.it/mercato-immobiliare/veneto/venezia/",
 "IDE": "https://www.idealista.it/valutazione-di-immobili/mestre-venezia",
 "MIT": "https://immobiliare.mitula.it/casa-mestre",
 "CAA": "https://www.caasa.it/veneto/venezia/venezia/vendita-65f71407-opinione.html",
 "MII": "https://www.mercato-immobiliare.info/veneto/venezia/venezia.html",
 "WIK": "https://www.wikicasa.it/en/real-estate-quotation/venezia/zona-mestre-carpenedo/",
 "RAP": "https://realadvisor.it/it/mercato-immobiliare/provincia-venezia",
 "RAQ3": "https://realadvisor.it/wp-content/uploads/2026/10/barometer-it-it-q3-2026.pdf",
 "IMP": "https://www.immobiliare.it/pt/mercato-immobiliare/veneto/venezia-provincia/",
 "IDQ3": "https://www.idealista.it/news/node/466941",
 "IDSTK": "https://www.idealista.it/news/node/490575",
 "IDAFQ3": "https://www.idealista.it/news/node/466569",
 "IDAFOT": "https://www.idealista.it/news/node/496729",
 "BDI": "https://www.bancaditalia.it/pubblicazioni/sondaggio-abitazioni/2026-sondaggio-abitazioni/03/index.html",
 "REQ": "https://requadro.com/residenziale-sottotono-e-attese-degli-agenti-indebolite-secondo-il-sondaggio-congiunturale-q3-26/",
 "IST": "https://www.istat.it/comunicato-stampa/prezzi-delle-abitazioni-dati-provvisori-ii-trimestre-2026/",
 "OMI": "https://www.idealista.it/news/node/448146",
 "OMICAL": "https://www.agenziaentrate.gov.it/portale/documents/d/guest/calendario_pubblicazioniomi_2026",
 "OMIQ": "https://www.facile.it/mutui/news/quotazioni-omi-primo-semestre-2026.html",
 "MOL1": "https://www.mutuionline.it/news/aggiornamento-tassi/00049050-aggiornamento-tassi-martedi-1-dicembre-2026.asp",
 "MSUP": "https://www.mutuisupermarket.it/andamento-tassi-irs-euribor/irs-eurirs/",
 "FAC18": "https://www.facile.it/mutui/news/aggiornamento-tassi-eurirs-euribor-18-novembre-2026.html",
 "MOLOT": "https://www.teleborsa.it/DettaglioNews/129_2026-11-09_TLB/Mutui-a-ottobre-Tan-medio-del-fisso-al-362-e-del-variabile-al-294.html",
 "TAEG": "https://www.simplybiz.eu/bancaditalia-mutui-tassi-erogazioni-settembre-2026/",
 "MUT": "https://www.mutui.it/news/mutui-online-novembre-2026.html",
 "BCE": "https://www.bancaditalia.it/media/bce-comunicati/documenti/2026/ecb.mp261029.it.pdf",
 "PMI": "https://www.pmi.it/finanza/risparmio/483777/tassi-bce-previsioni.html",
 "STR": "https://www.holidu.it/magazine/regole-affitti-brevi-venezia-per-host",
 "VEN": "https://www.dire.it/24-10-2024/1091787-basta-keykbox-venezia-affitti-lunghi/",
 "IDA": "https://www.idealista.it/affitto-case/mestre-venezia/con-affitto-lungo-termine/",
 "MOL8": "https://www.mutuionline.it/news/aggiornamento-tassi/00049129-aggiornamento-tassi-martedi-8-dicembre-2026.asp",
 "MOL7": "https://www.mutuionline.it/news/aggiornamento-tassi/00049124-aggiornamento-tassi-lunedi-7-dicembre-2026.asp",
 "IMMEN": "https://www.immobiliare.it/en/mercato-immobiliare/veneto/venezia/mestre-chirignago-marghera-catene/",
 "OMIQ3": "https://www.lacapitalenews.it/economia/mercato-immobiliare-compravendite-stabili-nel-terzo-trimestre-04-trainano-prima-casa-e-mutui/",
 "IMMT": "https://www.immobiliare.it/info/ufficio-stampa/2026/i-tempi-di-vendita-degli-immobili-crescono-in-tutta-italia-6-soprattutto-al-sud-e-nelle-isole-2832/",
 "IMMOSS": "https://quifinanza.it/mercato-immobiliare/mercato-immobiliare-novembre-2026/1022728/",
 "RCS": "https://www.radiocastelluccio.com/la-bce-alza-i-tassi-ma-il-mutuo-a-tasso-fisso-costa-meno-il-paradosso-di-dicembre/",
 "MOL14": "https://www.mutuionline.it/news/aggiornamento-tassi/00049253-aggiornamento-tassi-lunedi-14-dicembre-2026.asp",
 "MOL11": "https://www.mutuionline.it/news/aggiornamento-tassi/00049205-aggiornamento-tassi-venerdi-11-dicembre-2026.asp",
 "BCE93": "https://www.orafinanza.it/it/bce-gli-analisti-si-dividono-sui-tassi-dopo-l-ultimo-rialzo-dell-anno",
 "BCEWW": "https://www.we-wealth.com/news/preview-bce-riunione-dicembre-2026",
 "NOM": "https://www.soldionline.it/notizie/macroeconomia/case-compravendite-giu-a-763mila-nel-2026-cosa-sta-frenando-il-mercato",
 "VENREG": "https://hostmate.it/regole-affitti-brevi-venezia/",
}

# ---------- Mio immobile ----------
mi = wb.active; mi.title = "Mio_Immobile"
mi["A1"] = "Il mio immobile – INPUT (celle gialle da compilare)"; mi["A1"].font = T
rows = [("Indirizzo / zona", "DA INSERIRE – stima illustrativa su Mestre", "testo"),
("CAP", "DA INSERIRE", ""),
("Superficie commerciale (mq)", 80, "ESEMPIO: sostituire con il dato reale"),
("Prezzo richiesto di riferimento zona (€/mq)", "=Prezzi_Quotazioni!C12", "mediana tra portali (prezzo RICHIESTO), paniere fisso di 5 fonti"),
("Sconto medio richiesta→chiusura", "=Offerta_Ribassi!C5", "Banca d'Italia Q3-2026 (nazionale)"),
("Coefficiente stato/piano/classe energetica", 1.00, "1,00 = medio; 0,85 da ristrutturare; 1,10 ristrutturato/classe A-B"),
("Valore stimato centrale (€)", "=B5*B6*(1-B7)*B8", "STIMA (non transato)"),
("Ampiezza intervallo (±)", 0.07, "incertezza ±7% (campione ridotto)"),
("Valore minimo realistico (€)", "=B9*(1-B10)", ""),
("Valore massimo realistico (€)", "=B9*(1+B10)", ""),
("Valore stimato settimana precedente (€)", 161709.6, "report " + PREV + " (valore congelato)"),
("Variazione stimata vs settimana prec.", "=IF(B13=\"\",\"n.d.\",B9/B13-1)", ""),
("Debito residuo mutuo (€)", "", "DA INSERIRE se presente"),
("Tasso attuale mutuo", "", "DA INSERIRE"),
("Tipo tasso (fisso/variabile)", "", "DA INSERIRE"),
("Canone stimato mensile (€)", "=B5*Affitti_Rendimenti!C5", "canone RICHIESTO di zona × mq"),
("Rendimento lordo su valore stimato", "=B18*12/B9", ""),
]
hdr(mi, 2, ["Voce", "Valore", "Note / natura del dato"])
for i, (a, b, c) in enumerate(rows, 3):
    mi.cell(row=i, column=1, value=a); mi.cell(row=i, column=2, value=b); mi.cell(row=i, column=3, value=c)
for r in (3, 4, 5, 8, 10, 15, 16, 17): mi.cell(row=r, column=2).fill = INP
for r in (9, 11, 12, 13, 15, 18): mi.cell(row=r, column=2).number_format = '#,##0 €'
for r in (7, 10, 14, 16, 19): mi.cell(row=r, column=2).number_format = '0.0%'
mi["B6"].number_format = '#,##0 €'
widths(mi, [44, 22, 60])

# ---------- Prezzi e quotazioni ----------
p = wb.create_sheet("Prezzi_Quotazioni")
p["A1"] = "Prezzi e quotazioni – Mestre / Venezia / provincia (aggiornato " + D + ")"; p["A1"].font = T
cols = ["Area", "Fonte", "€/mq vendita", "Natura del dato", "Periodo dato", "Var. (vedi nota)", "Frequenza aggiornamento", "Link"]
hdr(p, 3, cols)
data = [
("Mestre-Chirignago-Marghera-Catene", "Immobiliare.it", 2122, "Prezzo richiesto (media)", "ott-2026", 2122/2109-1, "mensile – AGGIORNATO (set 2.109 → ott 2.122; var. m/m)", S["IMMEN"]),
("Mestre", "idealista", 1983, "Prezzo richiesto (media)", "ago-2026", None, "mensile – sito non raggiungibile", S["IDE"]),
("Mestre", "Mitula (aggreg. annunci)", 2190, "Prezzo richiesto (media)", "n.d.", None, "n.d.", S["MIT"]),
("Mestre – Bissuola", "Caasa", 2280, "Prezzo richiesto (stima)", "n.d.", None, "n.d.", S["CAA"]),
("Mestre", "mercato-immobiliare.info", 2250, "Prezzo richiesto (media)", "n.d.", None, "n.d.", S["MII"]),
]
for i, r in enumerate(data, 4):
    for j, v in enumerate(r, 1): p.cell(row=i, column=j, value=v)
p["A10"] = "Media Mestre (tra fonti)"; p["C10"] = "=AVERAGE(C4:C8)"
p["A11"] = "Dev. std tra fonti"; p["C11"] = "=STDEV(C4:C8)"
p["A12"] = "Mediana Mestre (tra fonti)"; p["C12"] = "=MEDIAN(C4:C8)"
p["D12"] = "NB: mediana delle medie di portale (paniere fisso), NON mediana degli annunci"
for r in (10, 11, 12): p.cell(row=r, column=1).font = Font(bold=True)
hdr(p, 14, cols)
d2 = [
("Comune di Venezia (totale)", "Immobiliare.it", 3432, "Prezzo richiesto (media)", "ott-2026", 0.026, "mensile (var. a/a) – AGGIORNATO da 3.423 (set)", S["IMP"]),
("Venezia – San Marco/Rialto", "Immobiliare.it", 6032, "Prezzo richiesto (media)", "set-2026", None, "mensile", S["IMM"]),
("Provincia di Venezia", "Immobiliare.it", 2815, "Prezzo richiesto (media)", "giu-2026", 0.0399, "mensile (var. a/a)", S["IMP"]),
("Provincia di Venezia", "RealAdvisor", 2058, "Valutazione automatica (AVM)", "ago-2026", 0.042, "mensile (var. a/a)", S["RAP"]),
("Mestre – zone OMI", "Agenzia Entrate OMI", None, "Quotazione ufficiale (min-max)", "1° sem 2026", "", "semestrale – DA INSERIRE da Geopoi", S["OMIQ"]),
("Italia – IPAB totale", "ISTAT", None, "Indice prezzi transati", "Q2-2026", 0.040, "trimestrale (var. a/a; Q3 il 17-dic-2026)", S["IST"]),
("Italia – IPAB nuove", "ISTAT", None, "Indice prezzi transati", "Q2-2026", 0.050, "trimestrale (var. a/a)", S["IST"]),
("Italia – IPAB esistenti", "ISTAT", None, "Indice prezzi transati", "Q2-2026", 0.037, "trimestrale (var. a/a)", S["IST"]),
]
for i, r in enumerate(d2, 15):
    for j, v in enumerate(r, 1): p.cell(row=i, column=j, value=v)
p["A24"] = "Gap richiesto vs OMI (Mestre)"; p["C24"] = '=IF(C19="","n.d. – inserire OMI medio in C19",C12/C19-1)'
p["A25"] = "Prezzo implicito di chiusura Mestre (richiesto × (1-sconto))"; p["C25"] = "=C12*(1-Offerta_Ribassi!C5)"
p["D25"] = "STIMA di prezzo transato (sconto nazionale BdI)"
p["A27"] = "NUOVI DATI DELLA SETTIMANA (fuori paniere, per non alterare la serie)"; p["A27"].font = Font(bold=True)
hdr(p, 28, cols)
d3 = [
("Mestre – Carpenedo", "Wikicasa", 2112, "Prezzo richiesto (media)", "ago-2026", 0.13, "mensile (var. a/a)", S["WIK"]),
("Italia – case usate", "idealista", 2031, "Prezzo richiesto (media)", "Q3-2026", -0.011, "trimestrale (var. t/t)", S["IDQ3"]),
("Comune di Venezia", "RealAdvisor barometro", 2906, "Valutazione automatica (AVM)", "Q3-2026", None, "trimestrale", S["RAQ3"]),
("Veneto", "RealAdvisor barometro", None, "Valutazione automatica (AVM)", "Q3-2026", -0.008, "trimestrale (var. t/t)", S["RAQ3"]),
("Veneto", "Immobiliare.it", 2283, "Prezzo richiesto (media)", "ott-2026", 0.0693, "mensile (var. a/a) – NUOVO 09/12", S["IMM"]),
("Italia", "Immobiliare.it Insights", None, "Prezzo richiesto (indice)", "ott-2026", 0.05, "mensile (var. a/a) – NUOVO 09/12; diverge da idealista Q3 (−1,1% t/t)", S["IMMOSS"]),
]
for i, r in enumerate(d3, 29):  # righe 29-34
    for j, v in enumerate(r, 1):
        c = p.cell(row=i, column=j, value=v); c.fill = NEW
for r in list(range(4, 9)) + list(range(15, 23)) + list(range(29, 35)) + [10, 11, 12, 25]: p.cell(row=r, column=3).number_format = '#,##0'
for r in list(range(4, 23)) + list(range(29, 35)): p.cell(row=r, column=6).number_format = '+0.0%;-0.0%'
p["C24"].number_format = '+0.0%;-0.0%'
p["C19"].fill = INP
widths(p, [40, 26, 14, 32, 13, 12, 36, 70])

# ---------- Offerta e ribassi ----------
o = wb.create_sheet("Offerta_Ribassi")
o["A1"] = "Offerta, domanda, ribassi e trattabilità"; o["A1"].font = T
hdr(o, 3, ["Indicatore", "Area", "Valore", "Periodo", "Valore periodo prec.", "Variazione", "Natura / note", "Link"])
od = [
("Saldo agenti: prezzi in aumento − diminuzione (p.p.)", "Italia", 0, "Q3-2026", 7, None, "Sondaggio BdI – ~1.500 agenzie (prossimo: feb-2027)", S["BDI"]),
("Sconto medio prezzo richiesto → chiusura", "Italia", 0.077, "Q3-2026", 0.071, None, "BdI (7,7% da tavole; arrotondato 8%)", S["REQ"]),
("Tempo medio di vendita (mesi)", "Italia", 5.5, "Q3-2026", 5.5, None, "BdI – stabile", S["REQ"]),
("Quota acquisti con mutuo", "Italia", 0.69, "Q3-2026", 0.63, None, "BdI – massimo dal Q2-2022", S["BDI"]),
("Saldo attese prezzi trimestre corrente (p.p.)", "Italia", -17, "Q3-2026", -15, None, "BdI", S["BDI"]),
("Saldo attese mercato biennio (p.p.)", "Italia", -21, "Q3-2026", -10, None, "BdI", S["BDI"]),
("Compravendite residenziali – var. a/a", "Italia", -0.004, "Q3-2026", 0.001, None, "OMI Q3-2026: ~174.000 compravendite; prima casa 73,6% (NUOVO 09/12, da stampa – PDF OMI non consultabile)", S["OMIQ3"]),
("Quota acquisti PF con mutuo (OMI)", "Italia", 0.466, "Q2-2026", 0.479, None, "OMI", S["OMI"]),
("Annunci attivi vendita", "Mestre", None, D, None, None, "LACUNA: portali non accessibili da questa sessione", "—"),
("Nuovi annunci settimana", "Mestre", None, D, None, None, "LACUNA", "—"),
("Annunci rimossi/venduti settimana", "Mestre", None, D, None, None, "LACUNA", "—"),
("% annunci con ribasso", "Mestre", None, D, None, None, "LACUNA", "—"),
("Ribasso medio", "Mestre", None, D, None, None, "LACUNA", "—"),
("Permanenza media online (giorni)", "Mestre", None, D, None, None, "LACUNA", "—"),
]
for i, r in enumerate(od, 4):
    for j, v in enumerate(r, 1): o.cell(row=i, column=j, value=v)
    o.cell(row=i, column=6, value=f'=IF(OR(C{i}="",E{i}=""),"n.d.",C{i}-E{i})')
    if i >= 12:
        o.cell(row=i, column=3).fill = INP; o.cell(row=i, column=5).fill = INP
for r in (5, 7, 10, 11, 15, 16):
    o.cell(row=r, column=3).number_format = '0.0%'; o.cell(row=r, column=5).number_format = '0.0%'; o.cell(row=r, column=6).number_format = '+0.0%;-0.0%'
o["A19"] = "Inventario Mestre: trend (da Storico)"
o["C19"] = '=IF(COUNT(Storico_Settimanale!E3:E200)<2,"n.d. (servono 2 settimane con annunci attivi)",IF(INDEX(Storico_Settimanale!F3:F200,COUNT(Storico_Settimanale!E3:E200))>0.02,"in aumento",IF(INDEX(Storico_Settimanale!F3:F200,COUNT(Storico_Settimanale!E3:E200))<-0.02,"in diminuzione","stabile")))'
o["A21"] = "Segmentazione (bilocali, trilocali, pregio, nuove costruzioni, da ristrutturare): da compilare con export annunci."
o["A23"] = "Indicatori nazionali dai portali (proxy dell'inventario)"; o["A23"].font = Font(bold=True)
hdr(o, 24, ["Indicatore", "Area", "Valore", "Periodo", "Valore periodo prec.", "Variazione", "Natura / note", "Link"])
nat = [("Stock annunci vendita – var. t/t", "Italia", -0.056, "Q3-2026", 0.012, None, "idealista; a/a −2,0%. Calo in tutti i grandi mercati", S["IDSTK"]),
       ("Prezzi richiesti case usate – var. t/t", "Italia", -0.011, "Q3-2026", 0.006, None, "idealista (metodologia aggiornata: confronti con cautela)", S["IDQ3"]),
       ("Tempo medio di vendita (mesi) – annunci", "Italia", 5.5, "2026", 5.2, None, "Immobiliare.it Insights: +6% a/a, in aumento in tutte le macro-aree", S["IMMT"]),
       ("Compravendite 2026 previste – var. a/a", "Italia", -0.011, "previsione 2026", None, None, "Nomisma 3° Osservatorio (01/12): ~763.000 compravendite; nuovo calo atteso nel 2027 (NUOVO 16/12, PREVISIONE non dato)", S["NOM"])]
for i, r in enumerate(nat, 25):
    for j, v in enumerate(r, 1):
        c = o.cell(row=i, column=j, value=v); c.fill = NEW
    o.cell(row=i, column=6, value=f'=IF(E{i}="","n.d.",C{i}-E{i})')
    for cc in (3, 5, 6): o.cell(row=i, column=cc).number_format = '+0.0%;-0.0%'
for cc in (3, 5, 6): o.cell(row=27, column=cc).number_format = '0.0'
widths(o, [50, 10, 12, 10, 14, 12, 52, 70])

# ---------- Mutui e tassi ----------
m = wb.create_sheet("Mutui_Tassi")
m["A1"] = "Mutui e tassi – mutuo tipo €250.000, anticipo 20%, 25 anni"; m["A1"].font = T
hdr(m, 3, ["Indicatore", "Valore attuale", "Data", "Valore report prec.", "Data prec.", "Variazione (p.p.)", "Link"])
md = [
("Euribor 1M", 0.02610, "14/12/2026", 0.02567, "08/12/2026", S["MOL14"]),
("Euribor 3M", 0.02903, "14/12/2026", 0.02753, "08/12/2026", S["MOL14"]),
("Euribor 6M", 0.03130, "14/12/2026", 0.03108, "08/12/2026", S["MOL14"]),
("Euribor 12M", 0.03287, "14/12/2026", 0.03303, "08/12/2026", S["MOL14"]),
("IRS 10A", 0.0322, "14/12/2026", 0.0327, "08/12/2026", S["MOL14"]),
("IRS 20A", 0.0329, "14/12/2026", 0.0332, "08/12/2026", S["MOL14"]),
("IRS 25A", 0.0324, "14/12/2026", 0.0327, "08/12/2026", S["MOL14"]),
("IRS 30A", 0.0317, "14/12/2026", 0.0320, "08/12/2026", S["MOL14"]),
("BCE tasso depositi", 0.025, "29/10/2026", 0.025, "29/10/2026", S["BCE"]),
("TAEG medio nuovi mutui casa (BdI)", 0.0405, "set-2026", 0.0399, "ago-2026", S["TAEG"]),
("Tasso iniziale medio FISSO (BdI)", 0.0367, "set-2026", None, "", S["TAEG"]),
("Tasso iniziale medio VARIABILE (BdI)", 0.0329, "set-2026", None, "", S["TAEG"]),
("Miglior offerta online fisso (TAN da)", 0.0299, "nov-2026", None, "", S["MUT"]),
("Miglior offerta online variabile (TAN da)", 0.0255, "nov-2026", None, "", S["MUT"]),
("TAN medio offerte FISSO (MutuiOnline)", 0.0362, "ott-2026", None, "", S["MOLOT"]),
("TAN medio offerte VARIABILE (MutuiOnline)", 0.0294, "ott-2026", None, "", S["MOLOT"]),
]
for i, r in enumerate(md, 4):
    m.cell(row=i, column=1, value=r[0]); m.cell(row=i, column=2, value=r[1]); m.cell(row=i, column=3, value=r[2])
    m.cell(row=i, column=4, value=r[3]); m.cell(row=i, column=5, value=r[4]); m.cell(row=i, column=7, value=r[5])
    m.cell(row=i, column=6, value=f'=IF(D{i}="","n.d.",(B{i}-D{i})*100)')
    for c in (2, 4): m.cell(row=i, column=c).number_format = '0.000%'
    m.cell(row=i, column=6).number_format = '+0.000;-0.000'
    if i >= 18:
        for c in range(1, 8): m.cell(row=i, column=c).fill = NEW
m["A21"] = "Calcolo rata"; m["A21"].font = Font(bold=True)
calc = [("Prezzo acquisto (€)", 250000), ("Anticipo %", 0.20), ("Importo mutuo (€)", "=B22*(1-B23)"), ("Durata (anni)", 25),
("Spread ipotetico su IRS (fisso)", 0.009), ("Tasso fisso indicativo (BdI)", "=B14"), ("Tasso variabile indicativo (BdI)", "=B15"),
("Rata mensile FISSO (€)", "=PMT(B27/12,B25*12,-B24)"), ("Rata mensile VARIABILE (€)", "=PMT(B28/12,B25*12,-B24)"),
("Tasso fisso costruito (IRS25+spread)", "=B10+B26"), ("Rata con IRS25+spread (€)", "=PMT(B31/12,B25*12,-B24)"),
("Rata stessa base report prec. (IRS25 prec.+spread)", "=PMT((D10+B26)/12,B25*12,-B24)"), ("Δ rata vs report prec. (€/mese)", "=B32-B33"),
("Sensitività: +0,25 p.p. sul fisso (€/mese)", "=PMT((B27+0.0025)/12,B25*12,-B24)-B29"),
("Reddito netto mensile minimo (rata ≤ 33%)", "=B29/0.33"),
("Variabile BdI + 0,25 p.p. (scenario rialzo BCE 17/12)", "=PMT((B28+0.0025)/12,B25*12,-B24)"),
("Rata variabile con Euribor 3M + spread 1,0% (€)", "=PMT((B5+0.01)/12,B25*12,-B24)"),
("Stessa rata con Euribor 3M report prec. (€)", "=PMT((D5+0.01)/12,B25*12,-B24)")]
for i, (a, b) in enumerate(calc, 22):
    m.cell(row=i, column=1, value=a); m.cell(row=i, column=2, value=b)
for r in (22, 24, 29, 30, 32, 33, 34, 35, 36, 37, 38, 39): m.cell(row=r, column=2).number_format = '#,##0.00 €'
for r in (23, 26, 27, 28, 31): m.cell(row=r, column=2).number_format = '0.00%'
for r in (22, 23, 25, 26): m.cell(row=r, column=2).fill = INP
m["C27"] = "BdI: media nuovi contratti; NON è un'offerta personalizzata"
m["A41"] = "Accessibilità credito (TAEG BdI)"; m["B41"] = '=IF(B13>D13,"in peggioramento",IF(B13<D13,"in miglioramento","stabile"))'
m["A42"] = "Settimana 08/12→14/12: Euribor 3M +15 bp (2,753%→2,903%) – il mercato monetario sconta già il rialzo BCE del 17/12 (probabilità ~93% sui derivati). Curva lunga ancora in calo: IRS 25A 3,24% (−3 bp), IRS 10A 3,22% (−5 bp). Differenza fisso−variabile in restringimento. Fixing MutuiOnline 14/12 (via estratto di ricerca: verificare sulla fonte)."
m["G42"] = S["BCE93"]
widths(m, [62, 16, 13, 17, 13, 15, 70])

# ---------- Affitti e rendimenti ----------
a = wb.create_sheet("Affitti_Rendimenti")
a["A1"] = "Affitti e rendimento lordo"; a["A1"].font = T
hdr(a, 3, ["Area", "Fonte", "Canone richiesto €/mq/mese", "Periodo", "Prezzo richiesto €/mq", "Rendimento lordo", "Var. canone", "Link"])
ad = [("Mestre-Chirignago-Marghera-Catene", "Immobiliare.it", 12.42, "set-2026", 2109, -0.022, S["IMM"]),
("Mestre (media)", "Media Immobiliare+idealista", "=AVERAGE(C4,C6)", "", "=Prezzi_Quotazioni!C12", None, ""),
("Mestre", "idealista", 13.3, "ago-2026", 1983, None, S["IDE"]),
("Mestre – lungo termine (snapshot annunci)", "idealista", 18.11, "nov-2026", None, None, S["IDA"]),
("Comune di Venezia (totale)", "Immobiliare.it", 15.38, "ott-2026", 3432, 15.38/15.51-1, S["IMP"]),
("Mestre – Carpenedo", "Wikicasa", 12.52, "ago-2026", 2112, None, S["WIK"]),
]
for i, r in enumerate(ad, 4):
    a.cell(row=i, column=1, value=r[0]); a.cell(row=i, column=2, value=r[1]); a.cell(row=i, column=3, value=r[2]); a.cell(row=i, column=4, value=r[3])
    a.cell(row=i, column=5, value=r[4]); a.cell(row=i, column=7, value=r[5]); a.cell(row=i, column=8, value=r[6])
    a.cell(row=i, column=6, value=f'=IF(E{i}="","n.d.",C{i}*12/E{i})'); a.cell(row=i, column=6).number_format = '0.00%'; a.cell(row=i, column=7).number_format = '+0.0%;-0.0%'
for c in range(1, 9): a.cell(row=9, column=c).fill = NEW
a["A11"] = "Rendimento lordo su prezzo di CHIUSURA stimato Mestre"; a["F11"] = "=C5*12/Prezzi_Quotazioni!C25"; a["F11"].number_format = '0.00%'
a["A13"] = "Canoni Italia (idealista): Q3-2026 +0,5% t/t, +1,8% a/a; ottobre 2026 −0,3% m/m, +2,3% a/a."; a["H13"] = S["IDAFOT"]
for c in range(1, 9): a.cell(row=13, column=c).fill = NEW
a["A15"] = "Note normative (verificare sul sito del Comune di Venezia):"; a["A15"].font = Font(bold=True)
notes = ["Locazione tradizionale 4+4 / concordato 3+2: canale prevalente in terraferma; verificare accordi territoriali per cedolare 10%.",
"Transitoria (1-18 mesi): richiede esigenza documentata; Venezia è la città con la quota più alta di transitori sull'offerta (~60%, idealista Q2).",
"Breve/turistica: Centro storico soggetto a regolamento comunale (limite base 120 gg/anno). La moratoria di 18 mesi scade il 31/12/2026: regole 2027 NON confermate dalle fonti consultate. CIN obbligatorio.",
"Lo 'snapshot' idealista lungo termine (18,11 €/mq) sovrarappresenta unità piccole: non confrontabile con le medie mensili."]
for i, n in enumerate(notes, 16): a.cell(row=i, column=1, value="• " + n)
a["H18"] = S["VEN"]
widths(a, [52, 26, 16, 10, 16, 14, 11, 70])

# ---------- Storico ----------
s = wb.create_sheet("Storico_Settimanale")
s["A1"] = "Storico settimanale – una riga per mercoledì. Righe passate = valori congelati; riga corrente = formule."; s["A1"].font = Font(bold=True)
hdr(s, 2, ["Data report", "Prezzo rich. Mestre €/mq", "Var. sett.", "Var. 4 sett.", "Annunci attivi Mestre", "Var. sett. annunci",
           "Canone Mestre €/mq", "IRS 25A", "Euribor 3M", "Sconto medio", "Tempi vendita (mesi)", "Var. 12 sett. prezzo",
           "Var. 52 sett. prezzo", "Leverage compratori (0-100)", "Lettura", "Trend 4 sett. IRS25 (p.p.)", "Trend 12 sett. IRS25 (p.p.)", "Trend 52 sett. IRS25 (p.p.)"])
hist = [  # valori congelati
    ("2026-11-25", 2190, None, 12.86, 0.0341, 0.02825, 0.077, 5.5, 50.6),
    ("2026-12-02", 2190, None, 12.86, 0.0340, 0.02783, 0.077, 5.5, 50.6),
    ("2026-12-09", 2190, None, 12.86, 0.0327, 0.02753, 0.077, 5.5, 50.6),
]
FIRST = 3
for k, h in enumerate(hist):
    r = FIRST + k
    s.cell(row=r, column=1, value=h[0]); s.cell(row=r, column=2, value=h[1]); s.cell(row=r, column=5, value=h[2])
    s.cell(row=r, column=7, value=h[3]); s.cell(row=r, column=8, value=h[4]); s.cell(row=r, column=9, value=h[5])
    s.cell(row=r, column=10, value=h[6]); s.cell(row=r, column=11, value=h[7]); s.cell(row=r, column=14, value=h[8])
cur = FIRST + len(hist)
s.cell(row=cur, column=1, value=D)
s.cell(row=cur, column=2, value="=Prezzi_Quotazioni!C12")
s.cell(row=cur, column=5).fill = INP
s.cell(row=cur, column=7, value="=Affitti_Rendimenti!C5")
s.cell(row=cur, column=8, value="=Mutui_Tassi!B10"); s.cell(row=cur, column=9, value="=Mutui_Tassi!B5")
s.cell(row=cur, column=10, value="=Offerta_Ribassi!C5"); s.cell(row=cur, column=11, value="=Offerta_Ribassi!C6")
s.cell(row=cur, column=14, value="=Decisioni!C20")
for c in range(1, 19): s.cell(row=cur, column=c).font = Font(bold=True)


def lag(col, rr, n, pct=True):
    if rr - n < FIRST:
        return "n.d."
    ref = f"{col}{rr - n}"
    if pct:
        return f'=IF(OR({col}{rr}="",{ref}=""),"n.d.",{col}{rr}/{ref}-1)'
    return f'=IF(OR({col}{rr}="",{ref}=""),"n.d.",({col}{rr}-{ref})*100)'


for rr in range(FIRST, 60):
    s.cell(row=rr, column=3, value=lag("B", rr, 1))
    s.cell(row=rr, column=4, value=lag("B", rr, 4))
    s.cell(row=rr, column=6, value=lag("E", rr, 1))
    s.cell(row=rr, column=12, value=lag("B", rr, 12))
    s.cell(row=rr, column=13, value=lag("B", rr, 52))
    s.cell(row=rr, column=16, value=lag("H", rr, 4, False))
    s.cell(row=rr, column=17, value=lag("H", rr, 12, False))
    s.cell(row=rr, column=18, value=lag("H", rr, 52, False))
    s.cell(row=rr, column=15, value=f'=IF(N{rr}="","",IF(N{rr}>=55,"Favorevole compratori",IF(N{rr}<=45,"Favorevole venditori","Equilibrato")))')
    for c in (3, 4, 6, 12, 13): s.cell(row=rr, column=c).number_format = '+0.0%;-0.0%'
    for c in (16, 17, 18): s.cell(row=rr, column=c).number_format = '+0.00;-0.00'
    s.cell(row=rr, column=8).number_format = '0.00%'; s.cell(row=rr, column=9).number_format = '0.000%'; s.cell(row=rr, column=10).number_format = '0.0%'
    s.cell(row=rr, column=14).number_format = '0.0'
s["A62"] = "Var. su 1/4/12/52 settimane = confronto con la riga di N settimane prima (\"n.d.\" finché lo storico non è abbastanza lungo). Ogni settimana: incollare come VALORI la riga corrente prima di aggiungerne una nuova."
s["A63"] = "Riga 2026-11-25: tassi del fixing 18/11. Riga 2026-12-02: fixing 01/12. Riga 2026-12-09: fixing 08/12. Riga 2026-12-16: fixing 14/12."
widths(s, [12, 14, 9, 9, 12, 11, 12, 9, 10, 10, 10, 11, 11, 14, 20, 12, 12, 12])

# ---------- Decisioni ----------
d = wb.create_sheet("Decisioni")
d["A1"] = "Decisioni operative e azioni (non è consulenza finanziaria personalizzata)"; d["A1"].font = T
hdr(d, 3, ["Area / oggetto", "Giudizio", "Confidenza", "Evidenza 1", "Evidenza 2", "Evidenza 3", "Rischio principale", "Azione entro 7 giorni"])
dd = [
("Mestre (area prioritaria Domia)", "MANTENERE", "Media", "Mediana paniere 2.190 €/mq (invariata); chiusura stimata ~2.021 €/mq con sconto BdI 7,7%", "Volumi deboli: OMI Q3 −0,4% a/a; Nomisma 2026 ~763.000 (−1,1%), calo atteso anche nel 2027", "Rendimento lordo ~7,0% (canone 12,9 €/mq), 7,6% sul prezzo di chiusura stimato", "Rialzo BCE del 17/12 e Euribor in salita frenano chi compra a variabile (69% degli acquisti usa il mutuo)", "Scaricare da Geopoi le quotazioni OMI del 1° sem. 2026 (zone Mestre) e inserirle in Prezzi_Quotazioni!C19"),
("Venezia centro storico", "MANTENERE", "Bassa", "Comune 3.432 €/mq a ottobre (+2,6% a/a), nessun dato più recente", "Canone comune 15,38 €/mq (ottobre); San Marco-Rialto 6.032 €/mq (set)", "Sperimentazione locazioni turistiche in scadenza il 31/12/2026 (mancano 15 giorni), nessuna proroga trovata", "Regime 2027 sulle locazioni turistiche ancora non chiarito", "Verificare con il Comune di Venezia (SUAP / delibere del Consiglio) cosa vale dal 01/01/2027 per chi affitta oltre 120 giorni"),
("Provincia di Venezia", "MANTENERE", "Bassa", "Veneto 2.283 €/mq, +6,9% a/a (Immobiliare.it ott.) vs −0,8% t/t (RealAdvisor Q3)", "Compravendite Italia Q3 −0,4% a/a; Nomisma 2026 −1,1%", "Stock annunci Italia −5,6% t/t (idealista Q3)", "Segnali divergenti tra portali; nessun dato provinciale OMI Q3 consultato", "Definire i comuni/CAP da monitorare per sostituire il dato provinciale"),
("Mutuo (se in essere a variabile)", "RINEGOZIARE O SURROGARE – da valutare", "Media", "Euribor 3M 2,903% (+15 bp in settimana), BCE +25 bp atteso il 17/12 (~93%)", "IRS 25A 3,24% (−3 bp): minimo delle rilevazioni del report", "Divario rata fisso (IRS25+0,9%) − variabile (Euribor+1%) sceso a ~26 €/mese (era ~46)", "Spread bancari non osservati; la curva lunga può risalire dopo le proiezioni BCE", "Chiedere entro il 23/12 due preventivi di surroga a tasso fisso e confrontare il TAEG con la propria banca o un mediatore creditizio abilitato"),
("Il mio immobile", "ATTENDERE", "Bassa", "Mancano superficie, indirizzo e stato: la stima è solo illustrativa", "Esempio 80 mq a Mestre ≈ 150–173 k€ (centrale ~162 k€, invariato)", "Mercato equilibrato: leverage 50,6/100", "Decisione su dati incompleti", "Compilare le celle gialle del foglio Mio_Immobile (mq, CAP, stato, mutuo)"),
]
for i, r in enumerate(dd, 4):
    for j, v in enumerate(r, 1):
        c = d.cell(row=i, column=j, value=v); c.alignment = Alignment(wrap_text=True, vertical="top")
d["A11"] = "Indicatore sintetico di leverage compratori/venditori (0 = venditori, 100 = compratori)"; d["A11"].font = Font(bold=True)
hdr(d, 12, ["Componente", "Valore", "Benchmark neutro", "Punti per unità", "Contributo"])
comp = [("Sconto medio (p.p.)", "=Offerta_Ribassi!C5*100", 9, 4),
("Tempi di vendita (mesi)", "=Offerta_Ribassi!C6", 7, 4),
("Saldo prezzi agenti (p.p.)", "=Offerta_Ribassi!C4", 5, -0.8),
("Saldo attese trimestre (p.p.)", "=Offerta_Ribassi!C8", -5, -0.5),
("TAEG medio mutui (%)", "=Mutui_Tassi!B13*100", 3.5, 6),
("Var. a/a prezzi IPAB (%)", "=Prezzi_Quotazioni!F20*100", 3, -1.5)]
for i, (a1, b, c, e) in enumerate(comp, 13):
    d.cell(row=i, column=1, value=a1); d.cell(row=i, column=2, value=b); d.cell(row=i, column=3, value=c); d.cell(row=i, column=4, value=e)
    d.cell(row=i, column=5, value=f"=(B{i}-C{i})*D{i}")
    for cc in (3, 4): d.cell(row=i, column=cc).fill = INP
d["A20"] = "Leverage compratori (0-100)"; d["C20"] = "=MAX(0,MIN(100,50+SUM(E13:E18)))"; d["A20"].font = Font(bold=True)
d["A21"] = "Semaforo"; d["C21"] = '=IF(C20>=55,"FAVOREVOLE COMPRATORI",IF(C20<=45,"FAVOREVOLE VENDITORI","EQUILIBRATO"))'
d["A22"] = "Benchmark neutri ≈ medie storiche BdI (sconto ~9%, tempi ~7 mesi); pesi e benchmark sono ipotesi modificabili (celle gialle). Le componenti sono trimestrali/mensili: l'indice cambia solo quando escono nuovi dati."
widths(d, [32, 22, 14, 40, 40, 40, 40, 48])
for i in range(4, 9): d.row_dimensions[i].height = 80

# ---------- Dati area ----------
ar = wb.create_sheet("Dati_Area")
ar["A1"] = "Anagrafica aree monitorate"; ar["A1"].font = T
hdr(ar, 3, ["Area", "Tipo", "CAP", "Zona OMI", "Priorità", "Prezzo rich. €/mq", "Canone €/mq", "Rend. lordo", "Giudizio", "Note"])
arr = [("Mestre", "Quartiere/terraferma", "30170-30175", "DA INSERIRE", "Alta (Domia)", "=Prezzi_Quotazioni!C12", "=Affitti_Rendimenti!C5", "=G4*12/F4", "=Decisioni!B4", ""),
("Venezia centro storico", "Città", "30121-30135", "DA INSERIRE", "Alta (Domia)", "=Prezzi_Quotazioni!C15", "=Affitti_Rendimenti!C8", "=G5*12/F5", "=Decisioni!B5", "dato comune intero incl. terraferma"),
("Provincia di Venezia", "Provincia", "—", "—", "Alta (Domia)", "=Prezzi_Quotazioni!C17", "", "", "=Decisioni!B6", ""),
("[INSERISCI CAP]", "CAP", "", "", "", "", "", "", "", "segnaposto non compilato nel prompt"),
("[INSERISCI ZONE]", "Comune/quartiere", "", "", "", "", "", "", "", ""),
("[INSERISCI CITTÀ]", "Area metropolitana", "", "", "", "", "", "", "", "")]
for i, r in enumerate(arr, 4):
    for j, v in enumerate(r, 1): ar.cell(row=i, column=j, value=v)
    ar.cell(row=i, column=6).number_format = '#,##0'; ar.cell(row=i, column=8).number_format = '0.0%'
widths(ar, [26, 20, 14, 14, 14, 14, 12, 11, 30, 40])

# ---------- Dashboard ----------
db = wb.create_sheet("Dashboard", 0)
db["A1"] = "Dashboard mercato immobiliare – Mestre / Venezia"; db["A1"].font = Font(bold=True, size=16)
db["A2"] = "Data report"; db["B2"] = D; db["C2"] = "report precedente: " + PREV
db["A3"] = "Semaforo mercato"; db["B3"] = "=Decisioni!C21"; db["C3"] = "=Decisioni!C20"; db["D3"] = "indice leverage 0-100 (settimana prec. 50,6)"
hdr(db, 5, ["KPI", "Valore", "Natura", "Var. vs report prec.", "Fonte/periodo"])
k = [("Prezzo richiesto Mestre (mediana fonti) €/mq", "=Prezzi_Quotazioni!C12", "richiesto", f"=Storico_Settimanale!C{cur}", "paniere 5 portali; Immobiliare.it aggiornato a ott."),
("Prezzo chiusura stimato Mestre €/mq", "=Prezzi_Quotazioni!C25", "stimato", "invariato", "richiesto × (1-sconto BdI)"),
("IPAB Italia a/a", "=Prezzi_Quotazioni!F20", "transato (indice)", "invariato (Q3 il 17/12)", "ISTAT Q2-2026"),
("Compravendite Italia a/a (OMI)", "=Offerta_Ribassi!C10", "transazioni", "invariato (trimestrale)", "OMI Q3-2026"),
("Stock annunci Italia t/t (idealista)", -0.056, "annunci", "invariato", "idealista Q3-2026"),
("Annunci attivi Mestre", '=IF(Offerta_Ribassi!C12="","n.d.",Offerta_Ribassi!C12)', "annunci", "n.d.", "LACUNA"),
("Nuovi annunci settimana", '=IF(Offerta_Ribassi!C13="","n.d.",Offerta_Ribassi!C13)', "annunci", "n.d.", "LACUNA"),
("Sconto medio richiesta→chiusura", "=Offerta_Ribassi!C5", "sondaggio", "invariato (trimestrale)", "BdI Q3-2026"),
("Tempi di vendita (mesi)", "=Offerta_Ribassi!C6", "sondaggio", "invariato (trimestrale)", "BdI Q3-2026"),
("IRS 25A", "=Mutui_Tassi!B10", "mercato", '=TEXT(Mutui_Tassi!F10*100,"+0;-0")&" bp vs 08/12"', "MutuiOnline 14/12"),
("Euribor 3M", "=Mutui_Tassi!B5", "mercato", '=TEXT(Mutui_Tassi!F5*100,"+0.0;-0.0")&" bp vs 08/12"', "MutuiOnline 14/12"),
("TAEG medio nuovi mutui", "=Mutui_Tassi!B13", "media BdI", "invariato (ottobre non ancora uscito)", "BdI set-2026"),
("Rata mutuo tipo (fisso BdI) €/mese", "=Mutui_Tassi!B29", "calcolo", "invariata", "200 k€, 25 anni"),
("Rata IRS25+spread 0,9% €/mese", "=Mutui_Tassi!B32", "calcolo", '=TEXT(Mutui_Tassi!B34,"+0.00;-0.00")&" €/mese"', "200 k€, 25 anni"),
("Canone richiesto Mestre €/mq/mese", "=Affitti_Rendimenti!C5", "richiesto", "invariato (nessun dato nuovo accessibile)", "portali ago–set"),
("Rendimento lordo Mestre", "=Affitti_Rendimenti!F5", "calcolo", "invariato", "canone/prezzo richiesto")]
for i, r in enumerate(k, 6):
    for j, v in enumerate(r, 1): db.cell(row=i, column=j, value=v)
fmt = {6: '#,##0', 7: '#,##0', 8: '+0.0%;-0.0%', 9: '+0.0%;-0.0%', 10: '+0.0%;-0.0%', 13: '0.0%', 14: '0.0', 15: '0.00%', 16: '0.000%', 17: '0.00%', 18: '#,##0 €', 19: '#,##0 €', 20: '0.00', 21: '0.0%'}
for r, f in fmt.items(): db.cell(row=r, column=2).number_format = f
db.cell(row=6, column=4).number_format = '+0.0%;-0.0%'
db["A23"] = "Sintesi"; db["A23"].font = Font(bold=True)
summ = ["1) Variabile in salita: Euribor 3M 2,903% (+15 bp in settimana) sconta il rialzo BCE del 17/12 (~93%). Rata variabile tipo (Euribor+1%) +16 €/mese a 1.045 €.",
"2) Fisso ancora in calo: IRS 25A 3,24% (−3 bp), IRS 10A 3,22% (−5 bp). Rata tipo IRS25+0,9%: 1.071 €/mese (−3 €). Divario fisso−variabile sceso a ~26 €/mese.",
"3) Volumi: Nomisma prevede ~763.000 compravendite nel 2026 (−1,1%) e un nuovo calo nel 2027, coerente con OMI Q3 −0,4% a/a.",
"4) Prezzi Mestre/Venezia: nessun aggiornamento verificabile (portali non raggiungibili); mediana paniere ferma a 2.190 €/mq. IPAB ISTAT Q3 atteso il 17/12.",
"5) Venezia: la sperimentazione sulle locazioni turistiche scade il 31/12/2026 e non risultano proroghe pubblicate. Lacune: annunci/ribassi a livello Mestre, TAEG BdI di ottobre."
]
for i, t in enumerate(summ, 24): db.cell(row=i, column=1, value=t)
db["A30"] = "Decisione consigliata"; db["A30"].font = Font(bold=True)
db["B30"] = "Mestre: MANTENERE (media) · Mio immobile: ATTENDERE (dati mancanti) · Mutuo variabile: preventivi di surroga a fisso entro il 23/12"
widths(db, [46, 22, 18, 34, 36])

# Fonti
f = wb.create_sheet("Fonti")
hdr(f, 1, ["Codice", "URL"])
for i, (kk, v) in enumerate(S.items(), 2): f.cell(row=i, column=1, value=kk); f.cell(row=i, column=2, value=v)
widths(f, [10, 110])
wb.save(out)
