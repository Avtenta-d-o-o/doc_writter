# Avtenta priprava ponudb

Delovni prostor za pripravo ponudb z uporabo uradne CGP predloge Avtenta.

## Datoteke

- `avtenta CGP.docx` – izvorna predloga.
- `generate_offer.py`, `generate_extension_offer.py` in `generate_sap_hana_hosting_offer.py` – skripte za ustvarjanje dokumentov.
- `.github/copilot-instructions.md` – navodila za delo s predlogo in dokumenti.
- `document_storage.py` – skupna pot za shranjevanje vseh generiranih dokumentov.
- `output/` – privatni arhiv generiranih Word dokumentov in PDF predogledov; generatorji dokumente samodejno commitajo in potisnejo v oddaljeni repozitorij.

## Pravilo shranjevanja in dostopa

Vsak generator z `document_storage.output_path(...)` ustvari Word dokument izključno v mapi `output/` in ga samodejno objavi v trenutno vejo repozitorija. Za PDF uporabite `document_storage.convert_to_pdf_and_publish(...)`, ki PDF ustvari v isti mapi in ga objavi. Ob napaki pri objavi se opravilo ustavi z napako, lokalna datoteka pa ostane na voljo za obnovitev.

Repozitorij mora ostati nastavljen kot **private**. Dostop imajo samo pooblaščeni sodelavci in uporabniki, ki jih posebej odobri lastnik repozitorija. Spreminjanje vidnosti, seznamov dostopa ali povezovanje dokumentov navzven brez odobritve lastnika ni dovoljeno.

## Zahteve

- Python 3
- Git with access to the private GitHub repository
- Paketa `python-docx` in `lxml`
- LibreOffice, če želite dokumente pretvarjati v PDF

Skripte zaženite iz korenske mape projekta. Ob vsakem zagonu pridobijo CGP predlogo iz `origin/main`; če posodobitev ne uspe, se skripta ustavi, namesto da bi uporabila zastarelo predlogo. Pred uporabo preglejte in po potrebi posodobite podatke, predpostavke ter komercialne pogoje v skripti.
