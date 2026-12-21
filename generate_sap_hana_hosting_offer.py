from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree
from zipfile import ZIP_DEFLATED, ZipFile
import os

from document_storage import output_path, publish_output_document
from template_sync import refresh_template

refresh_template()
TEMPLATE = "avtenta CGP.docx"
OUTPUT = str(output_path("SAP_HANA_Hosting_Offer_Testna_doo.docx"))


def clear_paragraph(paragraph):
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.style = "Normal"
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.size = Pt(8)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)
    tc_pr.append(shading)


def set_column_width(cell, width_cm):
    tc_pr = cell._tc.get_or_add_tcPr()
    width = tc_pr.find(qn("w:tcW"))
    if width is None:
        width = OxmlElement("w:tcW")
        tc_pr.append(width)
    width.set(qn("w:w"), str(int(width_cm * 567)))
    width.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    row_properties = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    row_properties.append(header)


def set_numbering(paragraph, num_id):
    properties = paragraph._p.get_or_add_pPr()
    numbering = properties.find(qn("w:numPr"))
    if numbering is None:
        numbering = OxmlElement("w:numPr")
        properties.append(numbering)
    level = OxmlElement("w:ilvl")
    level.set(qn("w:val"), "0")
    number = OxmlElement("w:numId")
    number.set(qn("w:val"), str(num_id))
    numbering.append(level)
    numbering.append(number)


def add_heading(document, text, level=1):
    paragraph = document.add_paragraph(
        text, style=f"Heading {level}" if level <= 3 else "Heading 1"
    )
    paragraph.paragraph_format.keep_with_next = True
    return paragraph


def add_body(document, text, bold_prefix=None):
    paragraph = document.add_paragraph(style="Normal")
    if bold_prefix and text.startswith(bold_prefix):
        paragraph.add_run(bold_prefix).bold = True
        paragraph.add_run(text[len(bold_prefix):])
    else:
        paragraph.add_run(text)
    return paragraph


def add_bullet(document, text):
    paragraph = document.add_paragraph(style="List Paragraph")
    paragraph.add_run(text)
    set_numbering(paragraph, 23)
    return paragraph


def add_numbered(document, text):
    paragraph = document.add_paragraph(style="List Paragraph")
    paragraph.add_run(text)
    set_numbering(paragraph, 24)
    return paragraph


def add_table(document, headers, rows, widths):
    table = document.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Avtenta siv 4a"
    set_repeat_table_header(table.rows[0])
    for index, text in enumerate(headers):
        set_cell_text(table.rows[0].cells[index], text, bold=True)
        shade_cell(table.rows[0].cells[index], "CECECE")
        set_column_width(table.rows[0].cells[index], widths[index])
    for row in rows:
        cells = table.add_row().cells
        for index, text in enumerate(row):
            set_cell_text(cells[index], text)
            set_column_width(cells[index], widths[index])
    document.add_paragraph()
    return table


document = Document(TEMPLATE)

# Retain the template cover and styles, while replacing its sample content.
for table in list(document.tables):
    table._element.getparent().remove(table._element)

replacements = {
    "Stranka": "Testna d.o.o.",
    "Naslov": "SAP HANA Hosting Services",
    "Kraj": "Banja Luka, Bosnia and Herzegovina",
    "Ime Dokumenta": "COMMERCIAL OFFER",
    "XXXX": "SAP HANA HOSTING",
    "št. ponudbe: xxxx": "Offer no.: [TO BE ASSIGNED]",
    "Ljubljana, dd.mm.ll": "Ljubljana, 11 December 2026",
    "Spoštovani,": "Dear Ms Testna,\nAna Testna, IT Manager",
    "Lep pozdrav,": "Kind regards,",
    "Nagovor": (
        "Following the carve-out from its group, Testna d.o.o. requires an "
        "independent SAP landscape. This offer proposes hosted application "
        "and SAP HANA infrastructure across three data-centre locations in "
        "Slovenia, based on sizing prepared by Avtenta."
    ),
    "Ime Priimek": "Avtenta representative [TO BE CONFIRMED]",
    "email": "[email address to be confirmed]",
    "telefonska številka": "[telephone number to be confirmed]",
}
for paragraph in document.paragraphs:
    if paragraph.text in replacements:
        original = paragraph.text
        clear_paragraph(paragraph)
        paragraph.add_run(replacements[original])

cover_styles = {
    "Testna d.o.o.": "bold",
    "COMMERCIAL OFFER": "HEADER",
    "SAP HANA HOSTING": "sub header",
    "Offer no.: [TO BE ASSIGNED]": "sub header",
}
for paragraph in document.paragraphs:
    if paragraph.text in cover_styles:
        paragraph.style = document.styles[cover_styles[paragraph.text]]
    if paragraph.text.startswith("Dear Ms Testna,"):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

for index, paragraph in enumerate(document.paragraphs):
    if paragraph.text == "Naslov1":
        body = document._body._body
        for following in document.paragraphs[index + 1:]:
            body.remove(following._p)
        clear_paragraph(paragraph)
        break

add_heading(document, "1. Purpose and proposed scope")
add_body(
    document,
    "Avtenta proposes monthly hosting for Testna d.o.o.'s standalone SAP "
    "ERP, RMCA and PO environments following the carve-out. The infrastructure "
    "is provided by a partner data-centre operator in Slovenia. Avtenta "
    "prepared the sizing included in this offer."
)
add_body(
    document,
    "The proposed service covers the listed application VMs, SAP HANA "
    "capacity, 8 TB of backup storage, and a flat monthly application-server "
    "maintenance charge. Final scope, operational responsibilities and any "
    "unpriced items are subject to the confirmations listed below."
)

add_heading(document, "2. Data-centre and infrastructure design")
site_rows = [
    ("DC1 — Ljubljana", "Application VMs for PRD, DEV and TST/QA."),
    ("DC2 — Ljubljana", "Production SAP HANA: ERP, RMCA and PO."),
    (
        "DC3 — Maribor",
        "DEV/QA SAP HANA and disaster-recovery capacity for production HANA; "
        "synchronous replication of production is specified.",
    ),
]
add_table(
    document,
    ["Location", "Proposed placement"],
    site_rows,
    [4.1, 11.6],
)
add_body(
    document,
    "Continuity design: production HANA is placed at DC2, with synchronous "
    "replication to the DR capacity at DC3. The application tier is placed "
    "at DC1. This provides geographic separation for the stated HANA DR "
    "design; it is not, by itself, a defined service-availability commitment. "
    "Failover orchestration, application-tier recovery, testing frequency, "
    "and numeric RPO/RTO targets remain to be agreed."
)
add_body(
    document,
    "Security: the proposal separates production from non-production "
    "environments by placement. Specific physical and logical security "
    "controls—including administrative access, network segmentation, "
    "firewalling, encryption at rest/in transit, monitoring, vulnerability "
    "management and incident notification—must be confirmed with the "
    "data-centre partner before contracting."
)

add_heading(document, "3. Technical solution and sizing")
application_rows = [
    ("ERP application", "PRD", "1 VM — 4 vCPU, 32 GB RAM, 500 GB"),
    ("ERP application", "DEV + TST/QA", "2 VMs — each 4 vCPU, 16 GB RAM, 300 GB"),
    ("RMCA application", "PRD", "1 VM — 4 vCPU, 32 GB RAM, 500 GB"),
    ("RMCA application", "DEV + TST/QA", "2 VMs — each 4 vCPU, 16 GB RAM, 300 GB"),
    ("PO application", "PRD + DEV", "2 VMs — each 4 vCPU, 16 GB RAM, 300 GB"),
]
add_table(
    document,
    ["Application tier", "Environment", "Provisioned capacity"],
    application_rows,
    [4.0, 3.2, 8.5],
)
add_body(
    document,
    "Application tier total: 8 VMs (2 × 32 GB/500 GB and 6 × 16 GB/300 GB). "
    "A RHEL licence and Veeam backup licence are required for every application "
    "server; their inclusion in the quoted VM rates is not specified and must "
    "be confirmed."
)

hana_rows = [
    ("ERP + RMCA", "PRD, DC2 Ljubljana", "2 × 384 GB", "768 GB"),
    ("PO", "PRD, DC2 Ljubljana", "1 × 150 GB", "150 GB"),
    ("ERP + RMCA", "DEV/QA, DC3 Maribor", "4 × 256 GB", "1,024 GB"),
    ("PO", "DEV, DC3 Maribor", "1 × 150 GB", "150 GB"),
    ("Production mirror", "DR, DC3 Maribor", "Synchronous replica of PRD", "0.90 TB priced"),
]
add_table(
    document,
    ["HANA workload", "Environment / location", "Sizing", "Total memory"],
    hana_rows,
    [3.7, 4.3, 4.2, 3.5],
)
add_body(
    document,
    "Sizing check: PRD HANA is 2 × 384 GB + 150 GB = 918 GB, or approximately "
    "0.896 TiB (0.90 when rounded). DEV/QA HANA is 4 × 256 GB + 150 GB = "
    "1,174 GB, or approximately 1.146 TiB (1.15 when rounded). The DR quote "
    "of 0.90 TB matches a mirror of the stated PRD capacity. Therefore, the "
    "quoted 0.90 / 1.15 TB amounts match when the quote uses 1 TB as 1,024 GB "
    "(TiB-equivalent). If decimal TB (1 TB = 1,000 GB) is intended, the "
    "corresponding figures are 0.918 TB and 1.174 TB; the provider must confirm "
    "the unit convention and what capacity the HANA price covers."
)
add_body(
    document,
    "Backup: 8 TB of backup storage is priced below. HANA backups are stated "
    "to be retained for 30 days. Retention and backup coverage for application "
    "VMs and other data, backup frequency, restore testing and recovery "
    "responsibilities are not specified and require confirmation."
)

add_heading(document, "4. Monthly recurring charges")
price_rows = [
    ("Application VM — 32 GB RAM / 500 GB", "2 VMs × EUR 305.32", "610.64"),
    ("Application VM — 16 GB RAM / 300 GB", "6 VMs × EUR 213.80", "1,282.80"),
    ("Application server maintenance", "Monthly flat charge", "486.96"),
    ("Application services subtotal", "VMs + maintenance", "2,380.40"),
    ("Backup storage", "8 TB", "320.00"),
    ("SAP HANA production — Ljubljana", "0.90 TB", "1,083.39"),
    ("SAP HANA DR — Maribor", "0.90 TB", "1,083.39"),
    ("SAP HANA DEV/TST — Maribor", "1.15 TB", "1,385.51"),
    ("Application VM subtotal", "2 × 305.32 + 6 × 213.80", "1,893.44"),
    ("HANA subtotal", "Production + DR + DEV/TST", "3,552.29"),
    ("TOTAL MONTHLY — quoted items", "Excluding VAT", "6,252.69"),
]
add_table(
    document,
    ["Service component", "Quantity / basis", "EUR / month"],
    price_rows,
    [7.6, 5.2, 2.9],
)
add_body(
    document,
    "The total is the sum of all priced line items provided: application VMs "
    "(EUR 1,893.44) + application maintenance (EUR 486.96) + backup storage "
    "(EUR 320.00) + HANA (EUR 3,552.29) = EUR 6,252.69 per month, excluding "
    "VAT. RHEL and Veeam licence charges are not separately priced; the total "
    "must not be understood to include them unless the provider confirms they "
    "are included in the application VM rates."
)

add_heading(document, "5. Commercial terms")
add_bullet(document, "All amounts are monthly charges in EUR and exclude VAT.")
add_bullet(
    document,
    "Offer validity: 30 days from the issue date (11 December 2026).",
)
add_bullet(document, "Payment term: 30 days from invoice date.")
add_bullet(
    document,
    "Final price will be based on actual monthly consumption. The listed "
    "amount is an estimate based on the provided sizing and price list.",
)
add_bullet(
    document,
    "Any services, licences, connectivity, migration or other charges not "
    "priced in this offer require confirmation and, where applicable, a "
    "separate quotation.",
)

add_heading(document, "6. Assumptions and open items")
open_rows = [
    ("Service levels", "Availability SLA, support hours, incident priorities, response/resolution targets and maintenance windows are not provided."),
    ("RPO / RTO and DR", "Synchronous production HANA replication to DC3 is specified; numeric RPO/RTO, failover ownership, runbook and DR test schedule are open."),
    ("Connectivity", "Network path from Testna d.o.o. in Banja Luka to the Slovenian sites, bandwidth, VPN/private connectivity, redundancy, security and charges are open."),
    ("Migration", "Source systems, data migration, technical migration, cutover, testing, responsibilities, schedule and any migration fee are not specified; migration is not priced here."),
    ("Licences", "Confirm whether RHEL and Veeam licences for all 8 application VMs are included in VM prices or charged separately."),
    ("Backup", "Confirm backup coverage and retention for application VMs, backup frequency, restore testing, and whether the 8 TB is sufficient; only HANA backup retention of 30 days is stated."),
    ("HANA capacity units", "Confirm the 1,024 GB per TB (TiB-equivalent) basis used to match the HANA price bands, and whether quoted capacity means memory, storage or another billable metric."),
    ("Security and operations", "Confirm the partner's applicable security controls, access model, monitoring, patching, incident communications, data location commitments and operational responsibility split."),
]
add_table(
    document,
    ["Topic", "Assumption / open question"],
    open_rows,
    [3.5, 12.2],
)
add_body(
    document,
    "No numeric SLA, RPO/RTO, connectivity specification, migration scope or "
    "unlisted security control is committed by this offer. These items should "
    "be resolved with the infrastructure partner and Testna d.o.o. before "
    "service commencement."
)

add_heading(document, "7. Benefits of the proposed solution")
for item in [
    "A dedicated SAP landscape for Testna d.o.o. following the carve-out.",
    "Geographically separated Slovenian sites for applications, production HANA and non-production/DR HANA.",
    "Specified synchronous replication of production HANA to a separate site in Maribor.",
    "Separate PRD and DEV/TST/QA sizing for ERP, RMCA and PO workloads.",
    "Transparent monthly pricing based on the supplied capacity and actual consumption.",
]:
    add_bullet(document, item)

add_heading(document, "8. Acceptance")
add_body(document, "For Testna d.o.o.: ______________________________    Date: ______________")
add_body(document, "For Avtenta: ____________________________________    Date: ______________")

document.save(OUTPUT)

# The template contains a static contents page rather than an auto-updating TOC.
toc_titles = {
    "Predmet ponudbe": "Purpose and proposed scope",
    "Način in obseg izvajanja storitev": "Data-centre and infrastructure design",
    "Trajanja izvajanja podpore": "Technical solution and sizing",
    "Cena in opis storitev": "Monthly recurring charges",
    "Izvajanje dodatnih storitev": "Commercial terms",
    "Odzivni Čas": "Assumptions and open items",
    "Potni stroški": "Benefits of the proposed solution",
    "Predpostavke": "Acceptance",
}
temporary_output = OUTPUT + ".tmp"
with ZipFile(OUTPUT, "r") as source, ZipFile(temporary_output, "w", ZIP_DEFLATED) as target:
    for item in source.infolist():
        data = source.read(item.filename)
        if item.filename == "word/document.xml":
            root = etree.fromstring(data)
            namespace = {
                "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            }
            for node in root.xpath('.//w:t[text()="Vsebina"]', namespaces=namespace):
                node.text = "Contents"
            for index, (old_title, new_title) in enumerate(toc_titles.items(), 1):
                title_node = root.xpath(
                    ".//w:t[text()=$title]", namespaces=namespace, title=old_title
                )[0]
                paragraph = title_node
                while paragraph.tag != f"{{{namespace['w']}}}p":
                    paragraph = paragraph.getparent()
                fields = paragraph.xpath(".//w:t", namespaces=namespace)
                fields[0].text = str(index)
                fields[1].text = new_title
                fields[2].text = ""
            for old_title in (
                "Zaračunavanje in plačilni pogoji",
                "Poslovna skrivnost",
                "Veljavnost ponudbe",
            ):
                title_node = root.xpath(
                    ".//w:t[text()=$title]", namespaces=namespace, title=old_title
                )[0]
                paragraph = title_node
                while paragraph.tag != f"{{{namespace['w']}}}p":
                    paragraph = paragraph.getparent()
                paragraph.getparent().remove(paragraph)
            data = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone="yes"
            )
        target.writestr(item, data)
os.replace(temporary_output, OUTPUT)
publish_output_document(OUTPUT)
print(OUTPUT)
