# SN AutoMail

A small Python tool for scraping customer contact info from a lead workbook and optionally sending outreach mail through SMTP.

## Project layout

- `src/sn_automail/` - package source
- `data/raw/` - input workbooks
- `output/` - enriched workbooks and CSV outputs

## What it does

- Read a source workbook with `Company`, `Country`, `Category`, `Listing_URL`, `Contact_Method`
- Scrape contact info from the listing page first
- Optionally follow the company website and likely contact pages
- Write discovered emails and phones back to an enriched workbook
- Export a compact contacts CSV with `index`, `email`, `phone`
- Optionally send email when an email address is found

## Run

```powershell
python -m sn_automail --dry-run
```

You can limit the number of leads during testing:

```powershell
python -m sn_automail --dry-run --limit 10
```

## Outputs

Default outputs go to `output/`:

- `<input_name>_enriched.xlsx`
- `<input_name>_contacts.csv`

Optional detailed log CSV:

```powershell
python -m sn_automail --dry-run --csv-log output\run_log.csv
```

## Sending email

If you want to send mail, set SMTP environment variables or pass them on the command line:

- `SMTP_HOST`
- `SMTP_PORT`
- `SMTP_USER`
- `SMTP_PASS`
- `MAIL_FROM`
- `MAIL_REPLY_TO`
- `MAIL_SENDER_NAME`

Then run with `--send`.

## Input

Place the source workbook in `data/raw/` or pass `--input` directly.

## Files and output

- Input workbook: by default the newest `.xlsx` in the project root, then `data/raw/` as a fallback. You can also pass a custom path with `--input`.
- Template file: any UTF-8 text file passed with `--template`.
- Enriched workbook: `output/<input_name>_enriched.xlsx` by default, or a custom path via `--output`.
- Contacts CSV: `output/<input_name>_contacts.csv` by default, or a custom path via `--contacts-csv`.
- Detailed log CSV: only written when `--csv-log` is set.

Project folders:

- `data/raw/`: source workbooks
- `output/`: generated files

## CLI reference

- `--input <path>`: input Excel workbook.
- `--output <path>`: output enriched workbook.
- `--template <path>`: UTF-8 email template file.
- `--dry-run`: scrape only, do not send mail.
- `--send`: send mail through SMTP.
- `--limit <n>`: process only the first `n` leads.
- `--delay <seconds>`: delay between leads, default `1.2`.
- `--max-pages <n>`: max extra contact pages to inspect per lead, default `4`.
- `--subject <text>`: default subject when no template is provided.
- `--body <text>`: default body when no template is provided.
- `--smtp-host <host>`: SMTP server host.
- `--smtp-port <port>`: SMTP server port, default `587`.
- `--smtp-user <user>`: SMTP username.
- `--smtp-pass <pass>`: SMTP password.
- `--smtp-ssl`: use SMTP over SSL.
- `--smtp-starttls`: use STARTTLS, enabled by default.
- `--sender <email>`: From address; defaults to `--smtp-user` if empty.
- `--reply-to <email>`: optional reply-to address.
- `--sender-name <name>`: value for `{sender_name}` in the body template.
- `--csv-log <path>`: optional detailed CSV log output.
- `--contacts-csv <path>`: optional compact contacts CSV output.

## Example

```powershell
python -m src.sn_automail.cli ^
  --input data/leads.xlsx ^
  --template templates/outreach.txt ^
  --output output/leads_enriched.xlsx ^
  --contacts-csv output/leads_contacts.csv ^
  --csv-log output/leads_log.csv ^
  --sender me@company.com ^
  --sender-name "Alex Wang" ^
  --smtp-host smtp.gmail.com ^
  --smtp-port 587 ^
  --smtp-user me@company.com ^
  --smtp-pass "your-password" ^
  --send
```

For scrape-only mode:

```powershell
python -m src.sn_automail.cli --input data/leads.xlsx --dry-run
```
