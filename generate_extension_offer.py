from copy import deepcopy
from datetime import date
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree
import os

from document_storage import output_path, publish_output_document
from template_sync import refresh_template

refresh_template()
TEMPLATE = "avtenta CGP.docx"
OUTPUT = str(output_path("Ponudba_SAP_Joule_LeanIX_Signavio_Testna_doo.docx"))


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


def set_numbering(p, num_id):
    p_pr = p._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        num_pr.set(qn("w:val"), "0")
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


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Paragraph")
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

for table in list(doc.tables):
    table._element.getparent().remove(table._element)

replacements = {
    "Stranka": "Testna d.o.o.",
    "Naslov": "Ponudba za razširitev SAP Joule z LeanIX in Signavio",
    "Kraj": "Ljubljana",
    "Ime Dokumenta": "PONUDBA",
    "XXXX": "SAP JOULE, LEANIX IN SIGNAVIO",
    "št. ponudbe: xxxx": "št. ponudbe: [PREDPOSTAVKA – določiti pred oddajo]",
    "Ljubljana, dd.mm.ll": "Ljubljana, 11. december 2026",
    "Spoštovani,": "Spoštovani,\nJanez Novak, vodja IT",
    "Nagovor": (
        "Testna d.o.o. želi razširiti obstoječe SAP Joule okolje z vpogledom "
        "v IT okolje prek SAP LeanIX ter razumevanjem in analizo procesa "
        "Order-to-Cash prek SAP Signavio."
    ),
    "Ime Priimek": "[Ime pošiljatelja – PREDPOSTAVKA]",
    "email": "[e-poštni naslov – PREDPOSTAVKA]",
    "telefonska številka": "[telelefon – PREDPOSTAVKA]",
}
for p in doc.paragraphs:
    if p.text in replacements:
        original_text = p.text
        clear_paragraph(p)
        p.add_run(replacements[original_text])

cover_styles = {
    "Testna d.o.o.": "bold",
    "PONUDBA": "HEADER",
    "SAP JOULE, LEANIX IN SIGNAVIO": "sub header",
    "št. ponudbe: [PREDPOSTAVKA – določiti pred oddajo]": "sub header",
}
for p in doc.paragraphs:
    if p.text in cover_styles:
        p.style = doc.styles[cover_styles[p.text]]

for i, p in enumerate(doc.paragraphs):
    if p.text == "Naslov1":
        remove_after(doc, i - 1)
        clear_paragraph(p)
        break

add_heading(doc, "1. Povzetek", 1)
add_body(
    doc,
    "Ponudba zajema 12-tedenski program, s katerim Testna d.o.o. poveže obstoječe SAP Joule okolje "
    "z SAP LeanIX in predlaganimi zmogljivostmi SAP Signavio za proces Order-to-Cash (O2C). "
    "Rezultat programa je operativni MVP: arhitekti lahko prek Joule poizvedujejo po IT okolju, "
    "procesni lastniki pa iščejo procese, razumejo njihov potek in vidijo ozka grla."
)
add_bullet(doc, "LeanIX: uporaba oziroma nadgradnja obstoječega repozitorija, dopolnitev osnutka podatkovnega modela in prikaz IT okolja v Joule.")
add_bullet(doc, "Signavio: vzpostavitev okolja, modeliranje procesa O2C, konfiguracija Process Intelligence in izvoz uporabnih vpogledov v Joule.")
add_bullet(doc, "Joule: razvoj integracijskih scenarijev nad LeanIX in Signavio, ob upoštevanju obstoječih 2 poslovnih skillov.")
add_bullet(doc, "Clean core: priprava združljive analize aplikacij, procesov, tveganj in odločitvenih točk za naslednji upgrade.")
add_body(doc, "Predmet ponudbe ne vključuje nakupa SAP licenc. LeanIX je že licenciran; nabava Signavio licenc ostane na stranki.")

add_heading(doc, "2. Obseg storitev po izdelku", 1)
add_heading(doc, "SAP LeanIX", 2)
add_bullet(doc, "Pregled obstoječega fact sheet modela, hierarhije aplikacij in integracij ter popisnega stanja (trenutno približno 30 % aplikacij).")
add_bullet(doc, "Prednostna dopolnitev podatkov za omejen nabor kritičnih aplikacij, povezanih s S/4HANA in BTP.")
add_bullet(doc, "Standardni podatkovni slovar za lastnike, podporne sisteme, integracije, življenjske cikle in kritičnost.")
add_bullet(doc, "Preverjanje kakovosti podatkov, duplikatov in manjkajočih lastnikov; priprava navodil za nadaljnje vzdrževanje.")
add_bullet(doc, "Integracijska in tehnična vzpostavitev komunikacije med LeanIX in Joule, skladna z varnostnimi in avtorizacijskimi funkcijami okolja.")
add_bullet(doc, "Dva do trije Joule scenarija za poizvedbe po aplikacijah, lastnikih, integracijah ali odvisnostih.")
add_bullet(doc, "Podloga za oceno clean core in podpora pri uvrstitvi aplikacijskih odvisnosti.")

add_heading(doc, "SAP Signavio", 2)
add_bullet(doc, "Upravljanje okolja: predloga delovnega prostora, skupine, vlog, začetni upravljavski postopki.")
add_bullet(doc, "Izvedba delavnice in popisa procesa O2C ter dokumentiranje glavnega toka in izjem.")
add_bullet(doc, "Modeliranje ciljnega procesa O2C v Process Manager za dogovorjen obseg od naročila do plačila.")
add_bullet(doc, "Vzpostavitev začasnega ali ciljnega Process Intelligence modela za analizirane odločitvene točke in ozka grla.")
add_bullet(doc, "Priprava osnovnih KPI in instrumentov: čas obdelave, čakalne faze, ponovitev aktivnosti, izvzete primere.")
add_bullet(doc, "Povezava procesnih vpogledov z Joule ter razvoj enega do dveh scenarijev iskanja ali povzetka procesa.")
add_bullet(doc, "Predaja upravljavskim lastnikom, opredelitev naslednjih korakov za širitev Signavio.")

add_heading(doc, "SAP Joule in integracije", 2)
add_bullet(doc, "Pregled obstoječih Joule Studio skillov in integracij.")
add_bullet(doc, "Arhitekturna zasnova novih LeanIX in Signavio uporabljenih agentov/skillov.")
add_bullet(doc, "Integracija in testiranje v obstoječem S/4HANA, BTP in SAP Build Work Zone okolju.")
add_bullet(doc, "Governance, vloge, dostopi in uporabniški scenariji za namensko testiranje.")

add_heading(doc, "Izven obsega", 1)
add_bullet(doc, "Licenčni stroški LeanIX in Signavio ter administrativni stroški tenantov.")
add_bullet(doc, "Celovit popis vseh aplikacij ali podatkovnih objektov LeanIX.")
add_bullet(doc, "Celotna redizajn in harmonizacija procesa O2C na vseh enotah.")
add_bullet(doc, "Priprava ali čiščenje velikih količin ERP procesnih dogodkov, če izvorni podatki niso v dogovorjeni kakovosti.")
add_bullet(doc, "Razvoj produktne integracije s sistemi, ki niso vključenih v potrjen MVP.")
add_bullet(doc, "Prenos vseh znanj, poročanj ali spremljanje po go-liveu izven dogovorjenega šolanja.")
add_bullet(doc, "Programska dopolnitev S/4HANA ali drugih ERP funkcionalnosti.")

add_heading(doc, "3. Predpogoji", 1)
prereq_rows = [
    ("SAP LeanIX licence", "Aktivna LeanIX licenca in administrator; stranka potrdi obseg funkcionalnosti."),
    ("SAP Signavio licence", "Predpostavljena nakupovalna odločitev in licence Process Manager ter Process Intelligence."),
    ("SSO in identiteta", "SAP IAS/SSO ali drug dogovorjen način identitete mora biti povezan z Joule, LeanIX in Signavio."),
    ("BTP in Joule", "Aktivni tenant, uporabniški dostop, administrativna dovoljenja in delujoče obstoječe skill-e."),
    ("LeanIX podatki", "Aplikacijski fact sheet-i, lastniki, integracije in osnovni podatkovni standardi."),
    ("Signavio podatki", "Dogovorjen izvorni sistem ali event log za O2C ter primerne podatkovne polja."),
    ("Kakovost podatkov", "Popis kritičnih aplikacij in procesnih podatkov mora omogočiti MVP brez obsežnega čiščenja."),
    ("UAT in odobritve", "Imenovani lastniki, uporabniki in odziv v dogovorjenem roku."),
]
add_table(doc, ["Predpogoj", "Potreben rezultat"], prereq_rows, widths=[4.2, 11.5])

add_heading(doc, "4. Pristop po fazah", 1)
phase_rows = [
    ("1. Odkritje", "1.–2. teden", "Cilji, data in system inventory, LeanIX fact sheet scope, O2C scope, zadovoljive licence in SSO."),
    ("2. Dizajn", "3. teden", "Zasnova podatkovnega modela, procesu, Joule agentov/skillov, varnosti in sprejemnih kriterijev."),
    ("3. LeanIX MVP", "4.–6. teden", "Dopolnitev podatkov, kakovost, integracija z Joule in testiranje poizvedb."),
    ("4. Signavio MVP", "5.–8. teden", "Namestitev okolja, modeliranje O2C, Process Intelligence in Joule testni scenariji."),
    ("5. Integracija in testiranje", "9.–10. teden", "Skupni integracijski testi, UAT, odpravljenje pomanjklivosti."),
    ("6. Predaja", "11.–12. teden", "Šolanje, dokumentacija, go-live MVP, clean core delavnica in plan naslednjih korakov."),
]
add_table(doc, ["Faza", "Čas", "Rezultat"], phase_rows, widths=[3.5, 2.4, 9.8])

add_heading(doc, "5. Časovnica", 1)
add_body(doc, "Začetek: najkasneje 2 tedna po podpisu pogodbe in po potrditvi vseh kritičnih predpogoj.")
add_body(doc, "Cilj: zaključen MVP in predaja najkasneje v 12 tednih.")
add_body(doc, "Časovnica je okvirna in predpostavlja pravočasne licence, administrativne dostope, odobritve ter dostopnost strankine ekipe.")

add_heading(doc, "6. Ekipa", 1)
team_rows = [
    ("Projektni vodja", "Avtenta", "Načrt, statusi, odvisnosti in koordinacija."),
    ("SAP Enterprise arhitekt", "Avtenta", "LeanIX, BTP, S/4HANA, Joule in clean core arhitektura."),
    ("LeanIX arhitekt/konsultant", "Avtenta", "Podatkovni model, kakovost podatkov in Joule poizvedbe."),
    ("Signavio procesni strokovnjak", "Avtenta", "Process Manager, Process Intelligence, KPI in O2C model."),
    ("Joule/BTP razvijalec", "Avtenta", "Skill-i, integracije, testi in konfiguracija."),
    ("Vodja IT", "Testna d.o.o.", "Imenovanje lastnikov, odločitve in sponzorsko vodstvo."),
    ("Arhitekt", "Testna d.o.o.", "Delno sodelovanje, LeanIX lastnik podatkov in odobritve."),
    ("Poslovni lastniki O2C", "Testna d.o.o.", "PREDPOSTAVKA: lastnik procesa in ključni uporabniki; ne procesnega analitika."),
]
add_table(doc, ["Vloga", "Stranka", "Odgovornost"], team_rows, widths=[4.2, 3.0, 8.5])

add_heading(doc, "7. Ocena človek-dnevov", 1)
effort_rows = [
    ("Vodstvo projekta in delavnice", "12", "Načrt, governance, statusi, odločitve"),
    ("LeanIX analiza, podatki in Joule", "26", "Model, dopolnitev kritičnih podatkov, skill-i"),
    ("Signavio O2C in Intelligence", "28", "Process Manager, PI, KPI, Joule scenariji"),
    ("Joule/BTP arhitektura in integracije", "18", "Zasnova, razvijanje, avtorizacije, testi"),
    ("QA, UAT in popravki", "12", "Testni scenariji, UAT podpora, odpravitev"),
    ("Šolanje, dokumentacija in predaja", "8", "Administratorji, lastniki, clean core delavnica"),
    ("Rezerva za integracijske tveganje", "8", "Pogojevalna rezervna kapaciteta"),
    ("Skupaj", "112", "PREDPOSTAVKA; v okviru okvirnega cenovnega stropa"),
]
add_table(doc, ["Skupina", "Človek-dni", "Opomba"], effort_rows, widths=[8.2, 2.4, 5.1])
add_body(doc, "Ocena 112 človek-dnevov je okvirna in temelji na predpostavki, da je MVP omejen na O2C ter nažen slovar IT okolja.")

add_heading(doc, "8. Cena", 1)
add_heading(doc, "Okvirna cena storitev", 2)
add_body(doc, "Predlagana cena celotnega programa je do 80.000 EUR brez DDV.")
add_body(doc, "Ocena je po metodi fiksnega cenovnega okvira za zgoraj opredeljen obseg. Končni cenovni razcep in potek zaporedja se potrdi pred podpisom.")
add_heading(doc, "Ni vključenega", 2)
add_bullet(doc, "Licence LeanIX in Signavio, stroški SAP tenantov, procesnega inženiringa in tretjih sistemov.")
add_bullet(doc, "DDV, potni stroški ter stroški dodatnih oseb ali zunanjih izvajalcev.")
add_bullet(doc, "Nabava ali podaljšanje podpisnih in administrativnih certifikatov.")
add_heading(doc, "Plačila in veljavnost", 2)
add_bullet(doc, "PREDPOSTAVKA plačilnih pogojev: 40 % ob naročilu, 40 % po uspešnem UAT, 20 % ob poslovnem sprejemu MVP.")
add_bullet(doc, "Potni stroški se obračunajo ločeno po dogovorjeni ponudbi potovanja; večinoma predvideno delo na daljavo.")
add_bullet(doc, "Veljavnost ponudbe: predpostavljeno 30 dni od datuma izdaje.")

add_heading(doc, "9. Kaj je na strani stranke", 1)
client_rows = [
    ("Licenciranje", "LeanIX licence potrditi; Signavio Process Manager in Process Intelligence kupiti, aktivirati in dodeliti."),
    ("Skrbniške vloge", "Namestiti administratorje LeanIX, Signavio, IAS/SSO, SAP BTP/Joule in Work Zone."),
    ("Identitete in dostopi", "Pripraviti testne skupine, preslikavo vlog in dostope do S/4HANA, BTP, LeanIX in Signavio."),
    ("LeanIX podatki", "Zbrati fact sheet-e aplikacij, lastnike, integracije, kritičnost in pogojevanje življenjskega cikla."),
    ("Signavio podatki", "Določiti O2C proces, event log/izvorne podatke, KPI in lastnike."),
    ("Poslovne odločitve", "Zagotoviti vodjo IT, CFO sponzorskega feedbacka, LeanIX arhitekta in lastnike O2C."),
    ("Testiranje", "Imenovati UAT uporabnike in zagotoviti odziv ter odobritve v dogovorjenem roku."),
    ("Kvaliteta podatkov", "Odgovorna oseba za podatkovno kakovost in poprave manjkajočih ali napačnih podatkov."),
]
add_table(doc, ["Področje", "Strankine obveznosti"], client_rows, widths=[4.2, 11.5])

add_heading(doc, "10. Predpostavke", 1)
assumptions = [
    "LeanIX vsebuje licenco in repozitorij, dostopen administrator ter podatkovni model, ki ga je mogoče razširiti.",
    "Signavio Process Manager in Process Intelligence sta kupljena in omogočata uporabo za dogovorjeni O2C MVP.",
    "SAP LeanIX in Signavio sta dostopna prek varne identitete oziroma SSO in vključujeta Joule integration path.",
    "Obstoječe Joule in BTP okolje omogoča dodajanje skillingov oziroma integracij brez večjih platformskih sprememb.",
    "Za LeanIX je znana najmanj kritična skupina aplikacij in njihovih lastnikov.",
    "Za Signavio je na voljo dogovorjen O2C event log ali modelni izhod uporabne kakovosti.",
    "Stranka zagotovi približno 0,5–1 osebo/dan arhitekta in omogoči dostopnost lastnikov O2C po dogovorjenih delavnicah.",
    "Testiranje in odobritve potekajo v 12-tedenskem oknu.",
    "Delo poteka večinoma na daljavo; potovanja se dogovorijo ločeno.",
]
for text in assumptions:
    add_numbered(doc, text)

add_heading(doc, "11. Tveganja", 1)
risk_rows = [
    ("LeanIX podatki niso dovolj izpolnjeni", "Visoka", "Fokus na kritični nabor aplikacij, podatkovni zaporedje in jasna lastnika."),
    ("Signavio licence ali konfiguracija zamudijo", "Visoka", "Licenčna in administrativna tabela v tednu 1; v primeru zamude se preusmeri na LeanIX."),
    ("Process Intelligence nima ustreznega event loga", "Visoka", "V fazi 2 preveriti izvorne podatke; omejitev MVP na referenčno analizo."),
    ("SSO ali integracija Joule ne ustreza varnosti", "Srednja", "Zgodnje varnostne delavnice in prednostne merljive sprejemne kriterije."),
    ("Brez procesnega analitika na stranki", "Srednja", "Avtenta zagotovi procesno strokovno pomoč; lastnik stranke potrjuje procese."),
    ("UAT je preobremenjen ali prepočasen", "Srednja", "Ureditev UAT v fazi 2, imenovani uporabniki in tedenske odločitve."),
    ("Obseg presega MVP", "Srednja", "Formalna sprememba obsega, prioritizacija in ločena cenovna odobritev."),
]
add_table(doc, ["Tveganje", "Ocena", "Ukrep"], risk_rows, widths=[6.0, 2.2, 7.3])

add_heading(doc, "12. Veljavnost ponudbe", 1)
add_body(doc, "Predlagana veljavnost ponudbe je 30 dni od datuma izdaje.")
add_body(doc, "Številka ponudbe, pošiljatelj, kontaktni podatki, cenovni razcep in veljavnost morajo biti potrjeni pred podpisom.")

add_heading(doc, "Sporazumno sprejeto", 2)
add_body(doc, "Testna d.o.o.: _____________________________________   Datum: __________________")
add_body(doc, "Avtenta: _____________________________________________   Datum: __________________")

doc.save(OUTPUT)

toc_labels = {
    "Predmet ponudbe": "Povzetek",
    "Način in obseg izvajanja storitev": "Obseg storitev po izdelku",
    "Trajanja izvajanja podpore": "Pristop po fazah",
    "Cena in opis storitev": "Časovnica",
    "Izvajanje dodatnih storitev": "Ekipa",
    "Odzivni Čas": "Ocena človek-dnevov",
    "Potni stroški": "Cena",
    "Predpostavke": "Kaj je na strani stranke",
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
            data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        target.writestr(item, data)

os.replace(tmp_output, OUTPUT)
publish_output_document(OUTPUT)
print(OUTPUT)
