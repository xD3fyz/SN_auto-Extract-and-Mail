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
