# eml2md

Turns an email into something an agent can actually read.

An `.eml` file is a poor input for an LLM: MIME nesting, base64 blobs, quoted-printable
text, HTML soup, and attachments whose content is invisible without a parser per format.
`eml2md` flattens all of that into one folder of plain Markdown — the message and every
attachment, converted and cross-linked — so an agent can be pointed at `email.md` and
read the whole thread, spreadsheets and PDFs included, as ordinary text.

## Install

```bash
python -m venv env
./env/bin/pip install -r requirements.txt
```

## Use

```bash
python eml2md.py mail.eml output/
```

## Output

One flat folder per email, named `<date>_<subject-slug>`:

```
output/2026-08-05_quarterly-report/
    email.md                  the message — start here
    01_chart.png              image, kept as-is
    02_report.pdf             attachment, original
    02_report.pdf.md          attachment, converted
    03_fwd.eml                nested email, original
    03_fwd.eml.md             nested email, converted
    03_01_contract.pdf.md     attachment of the nested email
```

`email.md` opens with YAML frontmatter (subject, from, to, cc, date, message-id),
then the headers, then a list of attachments linking to each converted `.md`, then
the body. Attached emails and ZIP archives are unpacked into the same flat folder,
their contents prefixed with the parent's number, so an agent can follow one link
per attachment instead of unwrapping containers.

## Notes

- Text is preferred over HTML for the body; HTML is converted when there is no plain part.
- Attachments (PDF, DOCX, XLSX, PPTX, CSV, HTML, …) are converted with
  [markitdown](https://github.com/microsoft/markitdown). Originals are kept next to
  the Markdown.
- Images are extracted and kept as files — never converted — so they can be passed
  to a vision model separately.
- Runs fully offline. Nothing is sent anywhere, and there is no OCR: a scanned,
  image-only PDF yields little text, which is noted in the attachment list rather
  than failing the run. The same goes for anything else that cannot be converted.
