from copy import deepcopy
from datetime import date

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Cm, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree

from document_storage import output_path, publish_output_document
from template_sync import refresh_template

refresh_template()
TEMPLATE = "avtenta CGP.docx"
OUTPUT = str(output_path("Ponudba_SAP_Joule_Studio_Testna_doo.docx"))


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.style = "Normal"
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(8)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_numbering(p, num_id):
    p_pr = p._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        p_pr.append(num_pr)
    ilvl = num_pr.find(qn("w:ilvl"))
    if ilvl is None:
        ilvl = OxmlElement("w:ilvl")
        num_pr.append(ilvl)
    ilvl.set(qn("w:val"), "0")
    num = num_pr.find(qn("w:numId"))
    if num is None:
        num = OxmlElement("w:numId")
        num_pr.append(num)
    num.set(qn("w:val"), str(num_id))


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_col_width(cell, width_cm):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width_cm * 567)))
    tc_w.set(qn("w:type"), "dxa")


def remove_after(document, keep_index):
    body = document._body._body
    paragraphs = document.paragraphs
    for p in paragraphs[keep_index + 1:]:
        body.remove(p._p)


def clear_paragraph(p):
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(text, style=f"Heading {level}" if level <= 3 else "Heading 1")
    p.paragraph_format.keep_with_next = True
    return p


def add_body(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style="Normal")
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        r.bold = True
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Paragraph")
    p.style = doc.styles["List Paragraph"]
    p.add_run(text)
    set_numbering(p, 23)
    return p


def add_numbered(doc, text):
    p = doc.add_paragraph(style="List Paragraph")
    p.add_run(text)
    set_numbering(p, 24)
    return p


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Avtenta siv 4a"
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, text in enumerate(headers):
        set_cell_text(hdr.cells[i], text, bold=True)
        shade_cell(hdr.cells[i], "CECECE")
        if widths:
            set_col_width(hdr.cells[i], widths[i])
    for row in rows:
        cells = table.add_row().cells
        for i, text in enumerate(row):
            set_cell_text(cells[i], text)
            if widths:
                set_col_width(cells[i], widths[i])
    doc.add_paragraph()
    return table


doc = Document(TEMPLATE)

# Remove the template's decorative content-table placeholder. The offer uses
# purpose-built tables added below and this placeholder must not appear in the
# generated document.
for table in list(doc.tables):
    table._element.getparent().remove(table._element)

# Cover page and contact placeholders
replacements = {
    "Stranka": "Testna d.o.o.",
    "Naslov": "Ponudba za implementacijo SAP Joule Studio",
    "Kraj": "Ljubljana",
    "Ime Dokumenta": "PONUDBA",
    "XXXX": "IMPLEMENTACIJA SAP JOULE STUDIO",
    "št. ponudbe: xxxx": "št. ponudbe: [PREDPOSTAVKA – določiti pred oddajo]",
    "Ljubljana, dd.mm.ll": "Ljubljana, 11. december 2026",
    "Spoštovani,": "Spoštovani,",
    "Nagovor": (
        "Testna d.o.o. nam je zastavila namen uvajanja SAP Joule Studio za "
        "podporo operativnim uporabnikom v S/4HANA okolju. V tej ponudbi "
        "predlagamo izvedbo 2 obveznih custom Joule agentov/skillov, integracijo "
        "v SAP Build Work Zone, osnovni governance ter 1-dnevno šolanje."
    ),
    "Ime Priimek": "[Ime pošiljatelja – PREDPOSTAVKA]",
    "email": "[e-poštni naslov – PREDPOSTAVKA]",
    "telefonska številka": "[telefonska številka – PREDPOSTAVKA]",
}
for p in doc.paragraphs:
    original_text = p.text
    if original_text in replacements:
        clear_paragraph(p)
        p.add_run(replacements[original_text])

cover_styles = {
    "Testna d.o.o.": "bold",
    "PONUDBA": "HEADER",
    "IMPLEMENTACIJA SAP JOULE STUDIO": "sub header",
    "št. ponudbe: [PREDPOSTAVKA – določiti pred oddajo]": "sub header",
}
for p in doc.paragraphs:
    if p.text in cover_styles:
        p.style = doc.styles[cover_styles[p.text]]

# Replace Janez Novak as recipient in the main text after cover; no separate addressee field exists.
for p in doc.paragraphs:
    if p.text == "Spoštovani,":
        p.add_run("\nJanez Novak, vodja IT")

# Remove template style examples and keep the cover, letter, and static TOC layout.
for i, p in enumerate(doc.paragraphs):
    if p.text == "Naslov1":
        remove_after(doc, i - 1)
        clear_paragraph(p)
        break

add_heading(doc, "1. Predmet ponudbe", 1)
add_body(
    doc,
    "Avtenta ponuja implementacijo SAP Joule Studio za Testna d.o.o., proizvodno podjetje "
    "z okoli 400 zaposlenimi. Cilj je omogočiti uporabnikom priročen dostop do operativnih "
    "informacij iz SAP S/4HANA Cloud Private Edition prek Joule izkušenj, vgrajenih v obstoječi "
    "SAP Build Work Zone."
)
add_body(doc, "Obseg vključuje:")
add_bullet(doc, "Status naročila kupca – branje podatkov iz S/4HANA prek OData.")
add_bullet(doc, "Pregled odprtih nabavnih naročil po dobavitelju – branje podatkov iz S/4HANA prek OData.")
add_bullet(doc, "Opcijsko: povzetek zalog za izbrani material.")
add_bullet(doc, "Integracija v SAP Build Work Zone.")
add_bullet(doc, "Osnovni governance: vloge, dostopi in logiranje.")
add_bullet(doc, "1-dnevno uporabniško/tehnično šolanje brez izkušenj stranke s BTP.")

add_heading(doc, "2. Način in obseg izvajanja storitev", 1)
add_heading(doc, "Vključeno v osnovni obseg", 2)
add_bullet(doc, "Skupna delavnica za cilje, primeri uporabe, podatkovne vire in sprejemne kriterije.")
add_bullet(doc, "Analiza obstoječih S/4HANA OData endpointov in potrebnih avtorizacij.")
add_bullet(doc, "Priprava Joule agentov/skillov in službene logike za 2 obvezna scenarija.")
add_bullet(doc, "Povezava in testiranje skladno z aktivnim SAP BTP okoljem.")
add_bullet(doc, "Integracija uporabniške izkušnje v obstoječi SAP Build Work Zone.")
add_bullet(doc, "Osnovni RBAC model, ločitev vlog in preverjanje dostopov.")
add_bullet(doc, "Osnovno logiranje klicev, napak in uporabe; orodje zapisovanja se potrdi med dizajnom.")
add_bullet(doc, "Funkcionalni in integracijski testi; stranka izvede uporabniško potrditveno testiranje.")
add_bullet(doc, "Priročnik za skrbnike, tehnična dokumentacija in 1-dnevno šolanje.")
add_bullet(doc, "Podpora pri uvajanju in prehodu v poslovanje v 10-tedenskem načrtu.")

add_heading(doc, "Izven obsega", 1)
add_bullet(doc, "Licenčne stroške SAP, SAP BTP, Joule ali Work Zone.")
add_bullet(doc, "Vmesnike, razvoj ali prilagoditve S/4HANA, ki niso potrebni za dodeljene OData vire.")
add_bullet(doc, "Migracija podatkov ali čiščenje podatkov.")
add_bullet(doc, "Integracije s sistemi, ki niso omenjeni v tej ponudbi.")
add_bullet(doc, "Razširitev na večje število agentov, jezikov ali organizacijskih enot.")
add_bullet(doc, "20x24 ali podaljšana proizvodna podpora; predlagamo ločen dogovor o hypercare.")

add_heading(doc, "3. Pristop po fazah", 1)
rows = [
    ("1. Odkritje", "Teden 1–2", "Izdelava delovnega načrta, analiza podatkovnih virov, avtorizacij, primerov uporabe in sprejemnih kriterijev."),
    ("2. Dizajn", "Teden 3–4", "Dizajn Joule agentov/skillov, integracije, vlog, dostopov, logiranja in testnih scenarijev."),
    ("3. Izgradnja", "Teden 5–7", "Implementacija obeh agentov/skillov, OData integracij, Work Zone vključitve in osnovnega governance."),
    ("4. Testiranje", "Teden 8–9", "Funkcionalni, integracijski, varnostni testi, strankina UAT, odprave najdenih napak."),
    ("5. Go-live", "Teden 10", "Proizvodna priprava, 1-dnevno šolanje, predaja dokumentacije in podporen prenos."),
]
add_table(doc, ["Faza", "Okvirni čas", "Rezultat"], rows, widths=[3.1, 2.4, 10.2])

add_heading(doc, "4. Časovnica", 1)
add_body(doc, "Začetek: v roku 2 tednov po podpisu pogodbe, pod pogojem, da sta zagotovljena dostop do okolja in imenovani ključni strankini predstavniki.")
add_body(doc, "Cilj: go-live najkasneje v 10. tednu.")
add_body(doc, "Časovnica je predpostavka in je odvisna od pravočasnih odobritev, dostopnosti OData API-jev ter strankine aktivnosti pri testiranju.")

add_heading(doc, "5. Ekipa in vloge", 1)
team_rows = [
    ("Odgovorni projektni vodja", "Avtenta", "Načrtovanje, governance, poročanje, odločitve in koordinacija."),
    ("SAP/BTP arhitekt", "Avtenta", "Arhitektura rešitve, varnost, integracija in tehnične odločitve."),
    ("Joule/BTP razvijalec", "Avtenta", "Razvoj agentov/skillov, testi in konfiguracija BTP."),
    ("SAP S/4 integracijski razvijalec", "Avtenta", "Analiza in implementacija OData dostopov ter transformacije podatkov."),
    ("Work Zone strokovnjak", "Avtenta", "Integracija v obstoječi SAP Build Work Zone."),
    ("QA/strokovnjak za testiranje", "Avtenta", "Testna strategija, izvedba in dokumentiranje rezultatov."),
    ("Vodja IT / poslovni lastnik", "Testna d.o.o.", "Pogodbeno vodstvo, odločitve, dostopi in sprejemanje."),
    ("Ključni uporabniki", "Testna d.o.o.", "Delavnice, UAT, povratne informacije in sprejem."),
]
add_table(doc, ["Vloga", "Stranka", "Odgovornost"], team_rows, widths=[4.2, 3.0, 8.5])

add_heading(doc, "6. Ocena človek-dnevov", 1)
effort_rows = [
    ("Projektno vodstvo in koordinacija", "10", "2 vodja"),
    ("SAP/BTP arhitektura in governance", "14", "dizajn, dostopi, logiranje"),
    ("Joule/BTP razvoj – 2 obvezna agenta/skilla", "48", "implementacija, konfiguracija, testi"),
    ("SAP S/4 OData integracija", "22", "analiza, povezava, testiranje"),
    ("SAP Build Work Zone integracija", "10", "implementacija uporabniške izkušnje"),
    ("QA, UAT podpora in popravki", "20", "testna in sprejemna faza"),
    ("Šolanje in dokumentacija", "8", "1 dan šolanja, navodila, tehnična predaja"),
    ("Rezervna projektna kapaciteta", "16", "nepredvideni tehnični popravki v okviru cilja"),
    ("Skupaj osnovni obseg", "148", "predpostavljena ocena"),
    ("Opcija: povzetek zalog", "18", "predpostavljena ocena, vključena po ločeni potrditvi"),
]
add_table(doc, ["Postavka", "Človek-dni", "Opomba"], effort_rows, widths=[8.5, 2.4, 4.8])
add_body(doc, "Ocena je namenjena načrtovanju in je odvisna od potrjenih vnosnih podatkov ter dostopnosti okolja in stranke.")

add_heading(doc, "7. Cena in plačila", 1)
add_heading(doc, "Cena", 2)
add_body(doc, "Cena osnovnega obsega (status naročila kupca, pregled odprtih nabavnih naročil, integracija in governance): 52.000 EUR, brez DDV.")
add_body(doc, "Cena opcije povzetka zalog za izbrani material: do 8.000 EUR, brez DDV.")
add_body(doc, "Skupna okvirna cena ob izvajanju celotnega obsega je do 60.000 EUR, brez DDV.")

add_heading(doc, "Predlagani plačilni pogoji", 2)
add_bullet(doc, "Pogoji niso strankina dogovorjena zahteva; predlagamo 40 % ob naročilu, 40 % po uspešnem UAT, 20 % ob go-liveu.")
add_bullet(doc, "Potne stroške obračunamo ločeno po potrjenem načinu potovanja.")
add_bullet(doc, "V ceni niso zajeti licenčni, cestni, nočitveni ali drugi stroški tretjih oseb.")

add_heading(doc, "Odzivni čas", 2)
add_bullet(doc, "Med implementacijo: poslovni odziv Avtente v 1 poslovnem dnevu.")
add_bullet(doc, "Proizvodni incidenti po go-liveu: odgovorni čas ni del te ponudbe; predlagamo ločen hypercare ali vzdrževalni dogovor.")

add_heading(doc, "Potni stroški", 2)
add_body(doc, "Kraji izvedbe in pogostost osebnih obiskov niso podani. Predpostavka je večinoma delo na daljavo, z možnostjo dogovorjenih obiskov na sedežu stranke. Potni stroški se obračunajo ločeno.")

add_heading(doc, "8. Izven obsega", 1)
add_bullet(doc, "Licenciranje ali nakup SAP produktov.")
add_bullet(doc, "Nadgradnje ali spremembe infrastrukture SAP BTP/S/4HANA.")
add_bullet(doc, "Priprava podrobnih podatkovnih modelov ali čiščenje podatkov.")
add_bullet(doc, "Razvoj novih SAP backend servisov ali nestandardnih OData razširitev.")
add_bullet(doc, "Integracije z ERP, CRM ali drugimi sistemi brez dodatnega dogovora.")
add_bullet(doc, "Spremljanje in vzdrževanje po go-liveu, razen dogovorjene kratke podpornice.")
add_bullet(doc, "Sklepanje o poslovnih pravilih ali avtoritativnih lastnikih podatkov.")

add_heading(doc, "9. Predpostavke", 1)
assumptions = [
    "SAP BTP in SAP Build Work Zone sta aktivna in stranka ima potrebna administrativska dovoljenja.",
    "Razpoložljivi so poslovni in tehnični lastniki Statusa naročila kupca ter nabavnih naročil.",
    "Potrebni OData endpointi S/4HANA so dostopni, avtorizirani in podpirajo zahtevane operacije.",
    "Stranka zagotovi testna uporabniška in skupinska identiteta ter preslikavo vlog.",
    "Stranka zagotovi UAT uporabnike in odzivnost pri odločitvah v roku 2 poslovnih dni.",
    "Dostopi in okolja so pripravljeni najpozneje do konca 2. tedna.",
    "Osnovni logi se shranjujejo v že uporabljenem ali dogovorjenem BTP storitvenem orodju.",
    "Opcijski scenarij zalog se izvaja le po ločeni potrditvi obsega in podatkovnega vira.",
    "V ponudbi ni vključenih DDV, licenc, potnih stroškov in stroškov dodatnih tretjih oseb.",
]
for i, text in enumerate(assumptions, 1):
    add_numbered(doc, text)

add_heading(doc, "10. Tveganja", 1)
risk_rows = [
    ("OData endpointi niso na voljo ali niso primerni", "Višje", "Analiza virov v fazi 1; dogovor o alternativnem/SAP podpornem načinu."),
    ("Počasne strankine odobritve ali dostopi", "Srednje", "Imenovani odvisni lastniki, tedenski status in jasen dogovor o eskalaciji."),
    ("Nejasni razlike v vlogah in avtoritetah", "Srednje", "Dizajn RBAC v fazi 2, formalna potrditev stranke."),
    ("UAT in integracijsko testiranje se zamakne", "Srednje", "Testni načrt že v fazi 2; rezervna kapaciteta v zadnji fazi."),
    ("Dostop do Work Zone ni stabilen", "Srednje", "Preverjanje okolja zgodaj; ločevanje integracijskih napak od Joule logike."),
    ("BTP zmožnosti stranke niso poznane", "Srednje", "1-dnevno šolanje, dokumentacija, jasno predaja skrbništva."),
]
add_table(doc, ["Tveganje", "Ocena", "Ukrep"], risk_rows, widths=[6.0, 2.2, 7.3])

add_heading(doc, "11. Veljavnost ponudbe", 1)
add_body(doc, "Predlagana veljavnost ponudbe je 30 dni od datuma izdaje, razen če se dogovorjeno drugače.")
add_body(doc, "Pravilna številka ponudbe, imenovani pošiljatelj, veljavnost in plačilni pogoji so predpostavke, ki jih je treba potrditi pred podpisom.")

# Ensure a final sign-off line exists.
add_heading(doc, "Sporazumno sprejeto", 2)
add_body(doc, "Testna d.o.o.: _____________________________________   Datum: __________________")
add_body(doc, "Avtenta: _____________________________________________   Datum: __________________")

doc.save(OUTPUT)

# Replace the template's static TOC labels and page-number placeholders.
toc_labels = {
    "Predmet ponudbe": "Predmet ponudbe",
    "Način in obseg izvajanja storitev": "Način in obseg izvajanja storitev",
    "Trajanja izvajanja podpore": "Pristop po fazah",
    "Cena in opis storitev": "Časovnica",
    "Izvajanje dodatnih storitev": "Ekipa in vloge",
    "Odzivni Čas": "Ocena človek-dnevov",
    "Potni stroški": "Cena in plačila",
    "Predpostavke": "Izven obsega",
    "Zaračunavanje in plačilni pogoji": "Predpostavke",
    "Poslovna skrivnost": "Tveganja",
}

tmp_output = OUTPUT + ".tmp"
with ZipFile(OUTPUT, "r") as source, ZipFile(tmp_output, "w", ZIP_DEFLATED) as target:
    for item in source.infolist():
        data = source.read(item.filename)
        if item.filename == "word/document.xml":
            root = etree.fromstring(data)
            ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
            for node in root.xpath(".//w:t", namespaces=ns):
                if node.text in toc_labels:
                    node.text = toc_labels[node.text]
                elif node.text and node.text.strip() == "4":
                    node.text = ""
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        target.writestr(item, data)

import os
os.replace(tmp_output, OUTPUT)
publish_output_document(OUTPUT)
print(OUTPUT)
