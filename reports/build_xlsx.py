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


D = "2026-12-30"
PREV = "2026-12-23"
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
 "MOL22": "https://www.mutuionline.it/news/aggiornamento-tassi/00049413-aggiornamento-tassi-martedi-22-dicembre-2026.asp",
 "EU12": "https://www.euribor.com.es/2026/12/22/euribor-rompe-racha-alcista/",
 "BCE17": "https://www.mutuisupermarket.it/news-mutui/bce-terzo-rialzo-tassi-dicembre-2026/",
 "ISTQ3": "https://www.ansa.it/sito/notizie/topnews/2026/12/17/istat-i-prezzi-delle-case-nel-terzo-trimestre-salgono-del-4-annuo_7206de3e-5c88-45f8-a3ec-3f67d4b0d0d9.html",
 "ISTQ3B": "https://www.agenziagiornalisticaopinione.it/opinionmix/istat-prezzi-delle-abitazioni-dati-provvisori-iii-trimestre-2026/",
 "TAEGOT": "https://www.simplybiz.eu/bancaditalia-mutui-tassi-erogazioni-ottobre-2026/",
 "TASOT": "https://www.thequestion.it/tassi-medi-mutui/",
 "TANNOV": "https://www.agenziagiornalisticaopinione.it/opinionews-tn-aa/mutuionline-it-finanziamenti-a-novembre-tassi-in-calo-sul-fisso-in-trentino-alto-adige-tan-medio-al-351-e-variabile-al-299/",
 "IDPROV": "https://www.idealista.it/sala-stampa/report-prezzo-immobile/vendita/veneto/venezia-provincia/",
 "IDOTT": "https://www.edilizia.com/casa/prezzi-case-usate-ottobre-2026-idealista/",
 "IDAFVE": "https://www.idealista.it/sala-stampa/report-prezzo-immobile/affitto/veneto/venezia-provincia/venezia/",
 "IDANN": "https://www.idealista.it/cerca/vendita-case/mestre/",
 "IDANN7": "https://www.idealista.it/en/vendita-case/mestre-venezia/con-pubblicato_ultima-settimana/",
 "OMIE23": "https://www.gromia.com/prezzi-case/venezia/",
 "OMIOTT": "https://www.icatasto.com/quotazioni-immobiliari/venezia",
 "OMIVEN": "https://www.agenziaentrate.gov.it/portale/documents/20143/10101383/SR2026_VENETO.pdf/b9d7b4cb-c99d-7191-ca20-902b5540bbc9",
 "WIKSM": "https://www.wikicasa.it/quotazione-immobili/venezia/zona-san-marco/",
 "VENSIN": "https://www.nuovavenezia.it/regione/venezia-affitti-brevi-venturini-regole-ue-incentivi-6000-euro-case-residenti-voi4oits",
 "MOL29": "https://www.mutuionline.it/news/aggiornamento-tassi/00049436-aggiornamento-tassi-martedi-29-dicembre-2026.asp",
 "IDNOV": "https://www.idealista.it/news/immobiliare/residenziale/2026/12/03/526415-prezzi-delle-case-stabili-a-novembre-0-2-in-un-mese-0-6-in-un-anno-scopri-i",
 "BIL27": "https://www.idealista.it/news/finanza/economia/2026/12/29/553881-legge-di-bilancio-2027-approvata-le-novita-su-lavoro-pensioni-casa-e-famiglia",
 "CED27": "https://cafinforma.it/cedolare-secca-2027/",
 "BIBLUS": "https://biblus.acca.it/legge-di-bilancio-2027/",
 "IMUVE": "https://www.immobiliare.it/news/vivere-a/venezia/niente-imu-a-venezia-dal-1-gennaio-2027-a-chi-affitta-casa-ai-residenti-e-non-ai-turisti-609677/",
 "IMUMF": "https://www.milanofinanza.it/news/venezia-niente-imu-per-chi-affitta-a-canone-concordato-la-misura-finanziata-con-la-tassa-di-202612181003024373",
 "BCEFEB": "https://blog.gomutuo.it/blog/prossima-riunione-bce-calendario",
 "CAAMES": "https://www.caasa.it/venezia/venezia-zona-mestre/appartamento/in-vendita.html?page=5",
 "VENMAR": "https://www.veneziatoday.it/politica/affitti-brevi-moratoria-consiglio.html",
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
("Mestre", "idealista", 2116, "Prezzo richiesto (media)", "ott-2026", 0.047, "mensile (var. a/a; −1,0% m/m) – AGGIORNATO: prima 1.983 (ago) da altra pagina, serie NON confrontabile", S["IDPROV"]),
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
("Mestre Centro – zona OMI E23, stato normale", "Agenzia Entrate OMI (via Gromia/Icatasto)", 1750, "Quotazione ufficiale, centro di 1.650–1.850", "1° sem 2026", "", "semestrale – fonte secondaria, da confermare su Geopoi", S["OMIE23"]),
("Italia – IPAB totale", "ISTAT", None, "Indice prezzi transati", "Q3-2026", 0.040, "trimestrale (var. a/a; +0,6% t/t) – NUOVO 17/12, provvisorio", S["ISTQ3"]),
("Italia – IPAB nuove", "ISTAT", None, "Indice prezzi transati", "Q3-2026", 0.051, "trimestrale (var. a/a; +2,5% t/t)", S["ISTQ3B"]),
("Italia – IPAB esistenti", "ISTAT", None, "Indice prezzi transati", "Q3-2026", 0.038, "trimestrale (var. a/a; +0,3% t/t)", S["ISTQ3B"]),
]
for i, r in enumerate(d2, 15):
    for j, v in enumerate(r, 1): p.cell(row=i, column=j, value=v)
p["A24"] = "Gap richiesto vs OMI (Mestre)"; p["C24"] = '=IF(C19="","n.d. – inserire OMI medio in C19",C12/C19-1)'; p["D24"] = "tutta Mestre (richiesto) contro la sola zona E23 in stato normale: indicativo"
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
("Italia", "Immobiliare.it Insights", None, "Prezzo richiesto (indice)", "ott-2026", 0.05, "mensile (var. a/a) ; diverge da idealista Q3 (−1,1% t/t)", S["IMMOSS"]),
("Provincia di Venezia", "idealista", 2834, "Prezzo richiesto (media)", "nov-2026", 0.041, "mensile (var. a/a; −0,9% m/m da 2.859) – NUOVO 30/12", S["IDPROV"]),
("Venezia (escl. Mestre nella tabella idealista)", "idealista", 4975, "Prezzo richiesto (media)", "nov-2026", 4975/4970-1, "mensile (var. m/m calcolata su 4.970 di ott.) – NUOVO 30/12; non confrontabile con Immobiliare.it 3.432", S["IDNOV"]),
("Italia – case usate", "idealista", 2017, "Prezzo richiesto (media)", "nov-2026", 0.002, "mensile (var. m/m; +0,6% a/a) – NUOVO 30/12", S["IDNOV"]),
("Venezia – San Marco", "Wikicasa", 6757, "Prezzo richiesto (media)", "nov-2026", 0.26, "mensile (var. a/a) – NUOVO 23/12; campione piccolo, variazione poco affidabile", S["WIKSM"]),
("Mestre Centro – zona OMI E23, stato ottimo", "OMI (via Icatasto)", 2650, "Quotazione ufficiale, centro di 2.300–3.000", "2026 (semestre da verificare)", None, "semestrale – una sola fonte secondaria", S["OMIOTT"]),
("Mestre – appartamenti", "Caasa", 2340, "Prezzo richiesto (media annunci)", "non datato", None, "n.d. – NUOVO 30/12; fuori paniere (nel paniere c'è la pagina Bissuola)", S["CAAMES"]),
]
for i, r in enumerate(d3, 29):  # righe 29-40
    for j, v in enumerate(r, 1):
        c = p.cell(row=i, column=j, value=v); c.fill = NEW
for r in list(range(4, 9)) + list(range(15, 23)) + list(range(29, 41)) + [10, 11, 12, 25]: p.cell(row=r, column=3).number_format = '#,##0'
for r in list(range(4, 23)) + list(range(29, 41)): p.cell(row=r, column=6).number_format = '+0.0%;-0.0%'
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
("Compravendite residenziali – var. a/a", "Italia", -0.004, "Q3-2026", 0.001, None, "OMI Q3-2026: ~174.000 compravendite; prima casa 73,6% (da stampa)", S["OMIQ3"]),
("Quota acquisti PF con mutuo (OMI)", "Italia", 0.466, "Q2-2026", 0.479, None, "OMI", S["OMI"]),
("Annunci attivi vendita", "Mestre", 2203, "non datato", None, None, "idealista, conteggio da estratto di ricerca SENZA data: primo ordine di grandezza, non usato nello storico", S["IDANN"]),
("Nuovi annunci settimana", "Mestre", 100, "non datato", None, None, "idealista, filtro ultima settimana, circa 100; estratto senza data", S["IDANN7"]),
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
o["C19"] = '=IF(COUNT(Storico_Settimanale!F3:F59)=0,"n.d. (servono 2 settimane consecutive con annunci attivi)",IF(LOOKUP(9.9E+307,Storico_Settimanale!F3:F59)>0.02,"in aumento",IF(LOOKUP(9.9E+307,Storico_Settimanale!F3:F59)<-0.02,"in diminuzione","stabile")))'
o["A21"] = "Segmentazione (bilocali, trilocali, pregio, nuove costruzioni, da ristrutturare): da compilare con export annunci."
o["A23"] = "Indicatori nazionali dai portali (proxy dell'inventario)"; o["A23"].font = Font(bold=True)
hdr(o, 24, ["Indicatore", "Area", "Valore", "Periodo", "Valore periodo prec.", "Variazione", "Natura / note", "Link"])
nat = [("Stock annunci vendita – var. t/t", "Italia", -0.056, "Q3-2026", 0.012, None, "idealista; a/a −2,0%. Calo in tutti i grandi mercati", S["IDSTK"]),
       ("Prezzi richiesti case usate – var. t/t", "Italia", -0.011, "Q3-2026", 0.006, None, "idealista (metodologia aggiornata: confronti con cautela)", S["IDQ3"]),
       ("Tempo medio di vendita (mesi) – annunci", "Italia", 5.5, "2026", 5.2, None, "Immobiliare.it Insights: +6% a/a, in aumento in tutte le macro-aree", S["IMMT"]),
       ("Compravendite 2026 previste – var. a/a", "Italia", -0.011, "previsione 2026", None, None, "Nomisma 3° Osservatorio (01/12): ~763.000 compravendite; nuovo calo atteso nel 2027 (PREVISIONE, non dato)", S["NOM"])]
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
("Euribor 1M", 0.02733, "29/12/2026", 0.02710, "22/12/2026", S["MOL29"]),
("Euribor 3M", 0.02952, "29/12/2026", 0.02939, "22/12/2026", S["MOL29"]),
("Euribor 6M", 0.03162, "29/12/2026", 0.03162, "22/12/2026", S["MOL29"]),
("Euribor 12M", 0.03373, "29/12/2026", 0.03352, "22/12/2026", S["MOL29"]),
("IRS 10A", 0.0341, "29/12/2026", 0.0334, "22/12/2026", S["MOL29"]),
("IRS 20A", 0.0350, "29/12/2026", 0.0343, "22/12/2026", S["MOL29"]),
("IRS 25A", 0.0346, "29/12/2026", 0.0338, "22/12/2026", S["MOL29"]),
("IRS 30A", 0.0339, "29/12/2026", 0.0331, "22/12/2026", S["MOL29"]),
("BCE tasso depositi (in vigore dal 23/12)", 0.0275, "17/12/2026", 0.025, "29/10/2026", S["BCE17"]),
("TAEG medio nuovi mutui casa (BdI)", 0.0416, "ott-2026", 0.0405, "set-2026", S["TAEGOT"]),
("Tasso medio FISSO nuovi mutui (BdI, via stampa)", 0.0376, "ott-2026", 0.0367, "set-2026", S["TASOT"]),
("Tasso medio VARIABILE nuovi mutui (BdI, via stampa)", 0.0348, "ott-2026", 0.0329, "set-2026", S["TASOT"]),
("Miglior offerta online fisso (TAN da)", 0.0299, "nov-2026", None, "", S["MUT"]),
("Miglior offerta online variabile (TAN da)", 0.0255, "nov-2026", None, "", S["MUT"]),
("TAN medio offerte FISSO (MutuiOnline, 20-30 anni)", 0.0351, "nov-2026", 0.0362, "ott-2026", S["TANNOV"]),
("TAN medio offerte VARIABILE (MutuiOnline, 20-30 anni)", 0.0299, "nov-2026", 0.0293, "ott-2026", S["TANNOV"]),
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
("Variabile BdI ott. + 0,25 p.p. (effetto pieno rialzo BCE 17/12)", "=PMT((B28+0.0025)/12,B25*12,-B24)"),
("Rata variabile con Euribor 3M + spread 1,0% (€)", "=PMT((B5+0.01)/12,B25*12,-B24)"),
("Stessa rata con Euribor 3M report prec. (€)", "=PMT((D5+0.01)/12,B25*12,-B24)")]
for i, (a, b) in enumerate(calc, 22):
    m.cell(row=i, column=1, value=a); m.cell(row=i, column=2, value=b)
for r in (22, 24, 29, 30, 32, 33, 34, 35, 36, 37, 38, 39): m.cell(row=r, column=2).number_format = '#,##0.00 €'
for r in (23, 26, 27, 28, 31): m.cell(row=r, column=2).number_format = '0.00%'
for r in (22, 23, 25, 26): m.cell(row=r, column=2).fill = INP
m["C27"] = "BdI: media nuovi contratti; NON è un'offerta personalizzata"
m["A41"] = "Accessibilità credito (TAEG BdI)"; m["B41"] = '=IF(B13>D13,"in peggioramento",IF(B13<D13,"in miglioramento","stabile"))'
m["A42"] = "Settimana 22/12→29/12: curva lunga ancora in rialzo, IRS 25A 3,46% (+8 bp, dopo +14 bp la settimana prima), IRS 10A 3,41% (+7 bp). Euribor 3M quasi fermo a 2,952% (+1,3 bp). Prossima decisione BCE 04/02/2027: prevale l'attesa di tassi fermi. Fixing letti da estratto di ricerca: verificare sulla fonte."
m["G42"] = S["MOL29"]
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
("Venezia (serie idealista)", "idealista", 20.5, "nov-2026", 4975, 0.017, S["IDAFVE"]),
]
for i, r in enumerate(ad, 4):
    a.cell(row=i, column=1, value=r[0]); a.cell(row=i, column=2, value=r[1]); a.cell(row=i, column=3, value=r[2]); a.cell(row=i, column=4, value=r[3])
    a.cell(row=i, column=5, value=r[4]); a.cell(row=i, column=7, value=r[5]); a.cell(row=i, column=8, value=r[6])
    a.cell(row=i, column=6, value=f'=IF(E{i}="","n.d.",C{i}*12/E{i})'); a.cell(row=i, column=6).number_format = '0.00%'; a.cell(row=i, column=7).number_format = '+0.0%;-0.0%'
for c in range(1, 9): a.cell(row=10, column=c).fill = NEW
a["A11"] = "Rendimento lordo su prezzo di CHIUSURA stimato Mestre"; a["F11"] = "=C5*12/Prezzi_Quotazioni!C25"; a["F11"].number_format = '0.00%'
a["A13"] = "Canoni Italia (idealista): Q3-2026 +0,5% t/t, +1,8% a/a; ottobre 2026 −0,3% m/m, +2,3% a/a. Venezia novembre: 20,5 €/mq, +1,7% m/m, −0,7% a/a (prezzo di confronto: novembre)."; a["H13"] = S["IDAFOT"]
for c in range(1, 9): a.cell(row=13, column=c).fill = NEW
a["A15"] = "Note normative (verificare sul sito del Comune di Venezia):"; a["A15"].font = Font(bold=True)
notes = ["Locazione tradizionale 4+4 / concordato 3+2: canale prevalente in terraferma; verificare accordi territoriali per cedolare 10%.",
"Transitoria (1-18 mesi): richiede esigenza documentata; Venezia è la città con la quota più alta di transitori sull'offerta (~60%, idealista Q2).",
"Breve/turistica – CORREZIONE 23/12: i report precedenti indicavano una sperimentazione comunale (120 giorni / moratoria) in scadenza il 31/12/2026. Secondo la stampa locale il regolamento NON è mai stato approvato (voto bloccato in Consiglio a marzo 2026) e il 21/12 il sindaco lo ha definito abortito, in attesa di strumenti UE. Alcune guide di settore dicono il contrario: verificare con il Comune. CIN obbligatorio.",
"Lo 'snapshot' idealista lungo termine (18,11 €/mq) sovrarappresenta unità piccole: non confrontabile con le medie mensili."]
for i, n in enumerate(notes, 16): a.cell(row=i, column=1, value="• " + n)
a["A21"] = "Imposta sul canone: confronto per €10.000 di canone annuo (cedolare secca)"; a["A21"].font = Font(bold=True)
hdr(a, 22, ["Regime", "Condizione", "Canone annuo €", "Aliquota", "Imposta €", "Netto da cedolare €", "", "Link"])
ced = [("Concordato, contratto stipulato entro il 31/12/2026", "aliquota precedente", 0.10, S["CED27"]),
       ("Concordato, contratto stipulato nel 2027", "canoni 2027-2031; NUOVO 30/12", 0.05, S["BIL27"]),
       ("Concordato 2027, inquilino sotto i 36 anni alla stipula", "alcune fonti scrivono 'under 35'", 0.01, S["CED27"]),
       ("Canone libero 4+4", "aliquota ordinaria", 0.21, S["CED27"])]
for i, (x1, x2, x3, x4) in enumerate(ced, 23):
    a.cell(row=i, column=1, value=x1); a.cell(row=i, column=2, value=x2)
    a.cell(row=i, column=3, value=10000 if i == 23 else "=C23"); a.cell(row=i, column=4, value=x3)
    a.cell(row=i, column=5, value=f"=C{i}*D{i}"); a.cell(row=i, column=6, value=f"=C{i}-E{i}"); a.cell(row=i, column=8, value=x4)
    a.cell(row=i, column=4).number_format = '0%'
    for cc in (3, 5, 6): a.cell(row=i, column=cc).number_format = '#,##0 €'
a["C23"].fill = INP
a["A27"] = "Stesso canone solo per confronto fiscale: il canone concordato è di norma più basso di quello libero. IMU, registro e altre spese escluse. Vale nei comuni dove il concordato aveva già il 10%. Testo in Gazzetta Ufficiale da verificare con un commercialista."
a["A28"] = "IMU Venezia: dal 01/01/2027 azzerata per chi affitta a residenti a canone concordato in centro storico, Giudecca e isole; terraferma (Mestre) ESCLUSA. Fonti discordi sui rinnovi."; a["H28"] = S["IMUVE"]
a["H18"] = S["VENSIN"]; a["H19"] = S["VENMAR"]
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
    ("2026-12-16", 2190, None, 12.86, 0.0324, 0.02903, 0.077, 5.5, 50.6),
    ("2026-12-23", 2190, None, 12.86, 0.0338, 0.02939, 0.077, 5.5, 51.3),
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
s["A63"] = "Riga 2026-11-25: tassi del fixing 18/11. Riga 2026-12-02: fixing 01/12. Riga 2026-12-09: fixing 08/12. Riga 2026-12-16: fixing 14/12. Riga 2026-12-23: fixing 22/12. Riga 2026-12-30: fixing 29/12."
widths(s, [12, 14, 9, 9, 12, 11, 12, 9, 10, 10, 10, 11, 11, 14, 20, 12, 12, 12])

# ---------- Decisioni ----------
d = wb.create_sheet("Decisioni")
d["A1"] = "Decisioni operative e azioni (non è consulenza finanziaria personalizzata)"; d["A1"].font = T
hdr(d, 3, ["Area / oggetto", "Giudizio", "Confidenza", "Evidenza 1", "Evidenza 2", "Evidenza 3", "Rischio principale", "Azione entro 7 giorni"])
dd = [
('Mestre (area prioritaria Domia)', 'MANTENERE', 'Media', 'Mediana paniere 2.190 €/mq (invariata); richiesto circa 25% sopra la quotazione OMI di Mestre Centro in stato normale', 'IPAB Q3 +4,0% a/a ma compravendite Q3 −0,4% a/a; rendimento lordo ~7,0%', "Cedolare sul canone concordato dal 10% al 5% per i contratti stipulati nel 2027: 500 € in meno di imposta l'anno ogni 10.000 € di canone", 'IRS 25A salito di 22 bp in due settimane: meno capacità di spesa per chi compra a mutuo (69% degli acquisti)', 'Per i concordati in trattativa, valutare con il commercialista la firma dopo il 1° gennaio e la pubblicazione della legge: chi firma entro il 31/12 resta al 10%'),
('Mestre – immobili da ristrutturare', 'RISTRUTTURARE – solo con costi verificati', 'Bassa', 'OMI Mestre Centro: stato normale 1.650–1.850 €/mq, stato ottimo 2.300–3.000 €/mq (fonti secondarie)', "Divario tra i valori centrali ~900 €/mq: è il tetto di costo oltre il quale l'intervento non si ripaga sul prezzo", "Bonus ristrutturazioni 2027: 50% sull'abitazione principale, 36% negli altri casi, tetto 96.000 € per unità", "Fascia 'ottimo' da una sola fonte secondaria; costi dei lavori, imposte e tempi non inclusi", 'Chiedere un computo metrico per un immobile candidato e confrontarlo con la soglia di ~900 €/mq'),
('Venezia centro storico', 'MANTENERE', 'Bassa', 'idealista: 4.975 €/mq a novembre, +0,1% su ottobre', 'Canone idealista 20,5 €/mq a novembre, −0,7% a/a; rendimento lordo ~4,9%', 'Dal 01/01/2027 IMU azzerata per chi affitta a residenti a canone concordato (centro storico, Giudecca, isole), più cedolare al 5%', 'Fondi IMU limitati (200.000 € per il 2027 secondo Milano Finanza); fonti discordi sui rinnovi e modalità non definite', 'Chiedere al Comune (Ufficio Tributi) la delibera del 17/12 e i requisiti: contratti nuovi o anche rinnovi, domanda e scadenze'),
('Provincia di Venezia', 'MANTENERE', 'Bassa', 'idealista: 2.834 €/mq a novembre, −0,9% m/m, +4,1% a/a', 'Compravendite Italia Q3 −0,4% a/a; Nomisma 2026 −1,1%', 'Stock annunci Italia −5,6% t/t (idealista Q3)', 'Media provinciale che nasconde differenze forti tra costa ed entroterra', 'Definire i comuni/CAP da monitorare per sostituire il dato provinciale'),
('Mutuo (se in essere a variabile)', 'RINEGOZIARE O SURROGARE – da valutare', 'Media', 'IRS 25A 3,46%: +8 bp in una settimana, +22 bp dal 14/12', 'Euribor 3M 2,952% (+1,3 bp); BCE ferma fino alla riunione del 4 febbraio', 'Rata fisso (IRS25+0,9%) ~1.096 €/mese contro variabile (Euribor+1%) ~1.050 €: divario ~45 €/mese (era ~38)', 'Il fisso può salire ancora o ritracciare; gli spread bancari non sono osservati', 'Raccogliere due preventivi di surroga a fisso dal 4 gennaio, chiedendo per quanto è bloccato il tasso, e confrontare i TAEG con banca o mediatore creditizio abilitato'),
('Il mio immobile', 'ATTENDERE', 'Bassa', 'Mancano superficie, indirizzo e stato: la stima è solo illustrativa', 'Esempio 80 mq a Mestre ≈ 150–173 k€ (centrale ~162 k€, invariato)', 'Con la quotazione OMI E23 normale gli stessi 80 mq valgono 132–148 k€: la stima da portali può essere ottimistica', 'Decisione su dati incompleti', 'Compilare le celle gialle del foglio Mio_Immobile (mq, CAP, stato, mutuo)'),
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
for i in range(4, 10): d.row_dimensions[i].height = 80

# ---------- Dati area ----------
ar = wb.create_sheet("Dati_Area")
ar["A1"] = "Anagrafica aree monitorate"; ar["A1"].font = T
hdr(ar, 3, ["Area", "Tipo", "CAP", "Zona OMI", "Priorità", "Prezzo rich. €/mq", "Canone €/mq", "Rend. lordo", "Giudizio", "Note"])
arr = [("Mestre", "Quartiere/terraferma", "30170-30175", "DA INSERIRE", "Alta (Domia)", "=Prezzi_Quotazioni!C12", "=Affitti_Rendimenti!C5", "=G4*12/F4", "=Decisioni!B4", ""),
("Venezia centro storico", "Città", "30121-30135", "DA INSERIRE", "Alta (Domia)", "=Prezzi_Quotazioni!C15", "=Affitti_Rendimenti!C8", "=G5*12/F5", "=Decisioni!B6", "dato comune intero incl. terraferma"),
("Provincia di Venezia", "Provincia", "—", "—", "Alta (Domia)", "=Prezzi_Quotazioni!C17", "", "", "=Decisioni!B7", ""),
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
db["A3"] = "Semaforo mercato"; db["B3"] = "=Decisioni!C21"; db["C3"] = "=Decisioni!C20"; db["D3"] = "indice leverage 0-100 (settimana prec. 51,3; nessun nuovo dato nelle componenti)"
hdr(db, 5, ["KPI", "Valore", "Natura", "Var. vs report prec.", "Fonte/periodo"])
k = [("Prezzo richiesto Mestre (mediana fonti) €/mq", "=Prezzi_Quotazioni!C12", "richiesto", f"=Storico_Settimanale!C{cur}", "paniere 5 portali; idealista aggiornato a ott."),
("Prezzo chiusura stimato Mestre €/mq", "=Prezzi_Quotazioni!C25", "stimato", "invariato", "richiesto × (1-sconto BdI)"),
("IPAB Italia a/a", "=Prezzi_Quotazioni!F20", "transato (indice)", "invariato (trimestrale)", "ISTAT Q3-2026 provvisorio"),
("Compravendite Italia a/a (OMI)", "=Offerta_Ribassi!C10", "transazioni", "invariato (trimestrale)", "OMI Q3-2026"),
("Stock annunci Italia t/t (idealista)", -0.056, "annunci", "invariato", "idealista Q3-2026"),
("Annunci attivi Mestre", '=IF(Offerta_Ribassi!C12="","n.d.",Offerta_Ribassi!C12)', "annunci", "non aggiornato (conteggi discordi)", "idealista, estratto non datato"),
("Nuovi annunci settimana", '=IF(Offerta_Ribassi!C13="","n.d.",Offerta_Ribassi!C13)', "annunci", "non aggiornato (conteggi discordi)", "idealista, estratto non datato"),
("Sconto medio richiesta→chiusura", "=Offerta_Ribassi!C5", "sondaggio", "invariato (trimestrale)", "BdI Q3-2026"),
("Tempi di vendita (mesi)", "=Offerta_Ribassi!C6", "sondaggio", "invariato (trimestrale)", "BdI Q3-2026"),
("IRS 25A", "=Mutui_Tassi!B10", "mercato", '=TEXT(Mutui_Tassi!F10*100,"+0;-0")&" bp vs 22/12"', "MutuiOnline 29/12"),
("Euribor 3M", "=Mutui_Tassi!B5", "mercato", '=TEXT(Mutui_Tassi!F5*100,"+0.0;-0.0")&" bp vs 22/12"', "MutuiOnline 29/12"),
("TAEG medio nuovi mutui", "=Mutui_Tassi!B13", "media BdI", "invariato (ultimo dato: ottobre)", "BdI ott-2026"),
("Rata mutuo tipo (fisso BdI) €/mese", "=Mutui_Tassi!B29", "calcolo", "invariato (ultimo dato: ottobre)", "200 k€, 25 anni; BdI ott-2026"),
("Rata IRS25+spread 0,9% €/mese", "=Mutui_Tassi!B32", "calcolo", '=TEXT(Mutui_Tassi!B34,"+0.00;-0.00")&" €/mese"', "200 k€, 25 anni"),
("Canone richiesto Mestre €/mq/mese", "=Affitti_Rendimenti!C5", "richiesto", "invariato (nessun dato nuovo accessibile)", "portali ago–set"),
("Rendimento lordo Mestre", "=Affitti_Rendimenti!F5", "calcolo", "invariato", "canone/prezzo richiesto")]
for i, r in enumerate(k, 6):
    for j, v in enumerate(r, 1): db.cell(row=i, column=j, value=v)
fmt = {6: '#,##0', 7: '#,##0', 8: '+0.0%;-0.0%', 9: '+0.0%;-0.0%', 10: '+0.0%;-0.0%', 13: '0.0%', 14: '0.0', 15: '0.00%', 16: '0.000%', 17: '0.00%', 18: '#,##0 €', 19: '#,##0 €', 20: '0.00', 21: '0.0%'}
for r, f in fmt.items(): db.cell(row=r, column=2).number_format = f
db.cell(row=6, column=4).number_format = '+0.0%;-0.0%'
db["A23"] = "Sintesi"; db["A23"].font = Font(bold=True)
summ = ["1) MANOVRA 2027 approvata il 29/12: cedolare sul canone concordato dal 10% al 5% (1% se l'inquilino ha meno di 36 anni), solo per contratti stipulati nel 2027. Chi firma entro il 31/12 resta al 10%.",
"2) VENEZIA: dal 01/01/2027 IMU azzerata per chi affitta a residenti a canone concordato in centro storico, Giudecca e isole. Mestre e terraferma escluse.",
"3) Il fisso rincara ancora: IRS 25A 3,46% (+8 bp; +22 bp in due settimane). Rata tipo IRS25+0,9%: ~1.096 €/mese (+9 €).",
"4) Euribor 3M quasi fermo a 2,952% (+1,3 bp): rata tipo variabile ~1.050 €/mese (+1 €). Prossima decisione BCE il 4 febbraio.",
"5) Prezzi richiesti idealista a novembre: provincia 2.834 €/mq (−0,9% m/m, +4,1% a/a), Venezia 4.975 (+0,1% m/m). Mestre: nessun dato nuovo, mediana ferma a 2.190."
]
for i, t in enumerate(summ, 24): db.cell(row=i, column=1, value=t)
db["A30"] = "Decisione consigliata"; db["A30"].font = Font(bold=True)
db["B30"] = "Mestre: MANTENERE (media) · Mio immobile: ATTENDERE (dati mancanti) · Mutuo variabile: confrontare preventivi di surroga a fisso dal 4 gennaio · Concordati: firma dopo il 1° gennaio, da valutare"
widths(db, [46, 22, 18, 34, 36])

# Fonti
f = wb.create_sheet("Fonti")
hdr(f, 1, ["Codice", "URL"])
for i, (kk, v) in enumerate(S.items(), 2): f.cell(row=i, column=1, value=kk); f.cell(row=i, column=2, value=v)
widths(f, [10, 110])
wb.save(out)
