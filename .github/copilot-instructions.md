# Repository instructions

## Purpose and source of truth

This repository is a workspace for preparing Avtenta business documents, especially service offers. The root-level `avtenta CGP.docx` is the authoritative corporate identity (CGP) template and must be used whenever creating a document. Start from that file rather than recreating its visual design; preserve its page layout, branding, headers and footers, logos, and Word styles.

The template provides cover and contact placeholders (such as client, location, document title, offer number, date, salutation, and sender details), heading and body-text styles, and an offer structure covering services, duration, pricing, response time, travel costs, assumptions, payment terms, confidentiality, and validity. Replace placeholders with supplied information and retain the template's structure where applicable. Do not invent commercial terms or missing client details.

## Tables

- Every Word table must use the custom template style **"Avtenta siv 4a"** (`Avtentasiv4a`) from `avtenta CGP.docx`. Do not create tables with `Table Grid`, default Word styles, or a new/one-off table design.
- Use one consistent table appearance throughout a document: thin Word borders, no mixed border or shading schemes, and repeat the header row on every page.
- Format the header row with bold text and the template grey fill `CECECE`. Keep body cells without fill unless a specific template style explicitly requires one.
- Prefer 8 pt table text, vertically centered cells, and explicit content-based column widths. Keep tables within the page width and avoid widening or redesigning them table by table.
- When using `python-docx`, load the template before adding tables, set `table.style = "Avtenta siv 4a"`, and set the header shade to `CECECE`. Do not remove the template table style or replace it with local ad-hoc formatting.
- For every generated document, compare table counts, header styling, borders and page layout against `avtenta CGP.docx`; if a table looks inconsistent, fix the shared generator/style before regenerating.

## Lists and paragraph formats

- Use the list definitions inherited from `avtenta CGP.docx`: bullets use numbering ID `23` and decimal numbering uses numbering ID `24`. Do not emulate bullets or numbers by inserting literal `•`, `-`, or `1.` text.
- Bullet paragraphs use style `List Paragraph`, level 0, with the template bullet indent and hanging indent. Numbered paragraphs use style `List Paragraph`, level 0, and carry only their text content without a manual prefix.
- Preserve the template page margins (top 5 cm, bottom 2.75 cm, left 2 cm, right 2.5 cm) and template `Normal`, `Heading 1`, `Heading 2`, `Heading 3`, and `List Paragraph` styles.
- Do not add manual font sizes or paragraph spacing unless the supplied content explicitly requires a style override. Use the template styles as the source of truth.
- Preserve cover styles: title `HEADER`, subheader `sub header`, recipient label `bold`, and body text `Normal`.

## Document workflow

- Save every generated Word document (`.docx`) and every converted PDF in `output/`.
- Use `document_storage.output_path(...)` for generator output filenames. Do not save or copy generated documents to repository-root paths or separate ad-hoc folders.
- Before generation, `output/` must exist. The shared storage helper creates it automatically.
- After each Word document is fully generated, its generator calls `document_storage.publish_output_document(...)`. This force-adds only that file, creates a focused commit, and pushes it to the currently checked-out branch on `origin`.
- To create and publish a PDF, use `document_storage.convert_to_pdf_and_publish(...)`; do not run a separate conversion that skips publishing.
- Publishing checks that the current branch is synchronized with `origin`, and only pushes the generated-document commit.
- If publishing fails, report the error; do not silently claim the document was pushed. Keep the generated local file for recovery.
- Do not include unrelated staged or unstaged files in a generated-document commit. Do not use force-push.
- `output/*` is ignored by default; the shared publishing helper explicitly adds generated `.docx` and `.pdf` files.
- `convert_to_pdf_and_publish(...)` uses headless LibreOffice to render the PDF in `output/` and publish it. Run it from the project root, for example:

  ```sh
  python3 -c 'from document_storage import convert_to_pdf_and_publish; convert_to_pdf_and_publish("output/<document-name>.docx")'
  ```

- Respond with a Markdown link to each generated Word file in `output/`, so it can be downloaded.
- The template is Slovenian; write in Slovenian by default unless the request specifies another language.

## Access control

- The GitHub repository must remain private. Document access is allowed only to explicitly authorized repository collaborators and authorized Avtenta users.
- Do not publish generated documents, links, client data, or document contents outside the private repository.
- Generated documents may be committed and pushed only to this private repository using the shared helper; do not add them to pull requests.
- Before changing repository visibility or collaborator permissions, obtain explicit approval from the repository owner.

## Build, test, and lint

This workspace contains document assets rather than an application source tree. No project build, test, or lint commands are defined.
