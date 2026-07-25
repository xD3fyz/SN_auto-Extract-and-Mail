#!/usr/bin/env python3
"""Scrape contact info from a lead workbook and optionally send outreach mail.

Flow:
1. Read the workbook and collect lead rows.
2. Open each listing page and extract contact info directly from the listing.
3. If useful, follow the company's website and a few likely contact pages.
4. Write discovered emails and phone numbers back to a new workbook.
5. Export a compact contacts CSV with customer/email/phone.
6. Send email only when --send is supplied and an email address is available.
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import smtplib
import ssl
import sys
import time
from dataclasses import dataclass
from email.message import EmailMessage
from pathlib import Path
from typing import Iterable
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin, urlparse
from urllib.request import Request, urlopen

from openpyxl import load_workbook

# reviewed: fixed regular expression for using below
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
MAILTO_RE = re.compile(r"mailto:([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})", re.I)
HREF_RE = re.compile(r'href=["\']([^"\']+)["\']', re.I)
TITLE_RE = re.compile(r"<title[^>]*>(.*?)</title>", re.I | re.S)
TEXT_RE = re.compile(r"<[^>]+>")
TEL_RE = re.compile(r"tel:([^\"'\s>]+)", re.I)
ZALO_TEL_RE = re.compile(
    r"href=[\x22\x27]tel:([^\x22\x27]+)[\x22\x27].{0,400}?(?:Zalo|WhatsApp|Skype|Line)",
    re.I | re.S,
)
PHONE_RE = re.compile(r"(?:\+?\d[\d()\-\s]{6,}\d)")
EXCLUDED_EMAIL_DOMAINS = {"yellowpages.com.vn"}

WEBSITE_PATH_HINTS = (
    "website",
    "web-site",
    "official-site",
    "homepage",
    "home-page",
    "company-website",
)
CONTACT_PATH_HINTS = (
    "contact",
    "about",
    "impressum",
    "support",
    "service",
    "company",
    "reach-us",
)


# reviewed: load csv prep to use (fixed form)
@dataclass
class Lead:
    row: int
    company: str
    country: str
    category: str
    listing_url: str
    contact_method: str


# reviewed: fixed target info
@dataclass
class ContactInfo:
    homepage_url: str
    emails: list[str]
    phones: list[str]
    source_urls: list[str]
    notes: str


# reviewed: fixed web page info
@dataclass
class PageFetch:
    url: str
    html: str


# reviewed: find newest 1csv doc
def find_input_workbook(root: Path) -> Path:
    candidates = sorted(root.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not candidates:
        raw_dir = root / "data" / "raw"
        candidates = sorted(raw_dir.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not candidates:
        raise FileNotFoundError(f"No .xlsx file found in {root} or {root / 'data' / 'raw'}")
    return candidates[0]


# reviewed: trans any value to str without space
def safe_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


# reviewed: clean html tag for text
def strip_html(html: str) -> str:
    text = TEXT_RE.sub(" ", html)
    return re.sub(r"\s+", " ", text).strip()


# reviewed
def read_leads(path: Path) -> tuple[object, list[Lead], dict[str, int], str]:
    #get titles
    wb = load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    headers: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        header = safe_text(ws.cell(1, col).value)
        if header:
            headers[header] = col
    #
    
    #check if headers run correct
    required = ["Company", "Country", "Category", "Listing_URL", "Contact_Method"]
    missing = [name for name in required if name not in headers]
    if missing:
        raise ValueError(f"Missing expected columns: {missing}. Found: {list(headers)}")
    #
    
    #find real url here! fixed leads which an important data
    leads: list[Lead] = []
    for row in range(2, ws.max_row + 1):
        company = safe_text(ws.cell(row, headers["Company"]).value)
        listing_url = safe_text(ws.cell(row, headers["Listing_URL"]).value)
        if not company and not listing_url:
            continue
        leads.append(
            Lead(
                row=row,
                company=company,
                country=safe_text(ws.cell(row, headers["Country"]).value),
                category=safe_text(ws.cell(row, headers["Category"]).value),
                listing_url=listing_url,
                contact_method=safe_text(ws.cell(row, headers["Contact_Method"]).value),
            )
        )
    return wb, leads, headers, ws.title


# 缁熶竴鐨勬姄椤靛嚱鏁帮紝鍚庨潰鏃犺鎶?listing 杩樻槸瀹樼綉閮借蛋杩欓噷銆?
def fetch_url(url: str, timeout: int = 20) -> str:
    req = Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        },
    )
    with urlopen(req, timeout=timeout) as resp:
        charset = resp.headers.get_content_charset() or "utf-8"
        data = resp.read()
    return data.decode(charset, errors="ignore")


# reviewed: depend if same site
def same_site(url_a: str, url_b: str) -> bool:
    try:
        a = urlparse(url_a)
        b = urlparse(url_b)
        return a.netloc.lower() == b.netloc.lower()
    except Exception:
        return False


# reviewed: use urllib.parse pack to fix a useable url
def normalize_url(base: str, href: str) -> str:
    href = href.strip()
    if not href:
        return ""
    if href.startswith("//"):
        parsed = urlparse(base)
        return f"{parsed.scheme}:{href}"
    return urljoin(base, href)


# reviewed:  clean URL, delete "/" from behind
def clean_url(url: str) -> str:
    parsed = urlparse(url)
    if not parsed.scheme:
        return ""
    path = parsed.path.rstrip("/")
    return f"{parsed.scheme}://{parsed.netloc}{path}"


# reviewed: promise not repeat
def dedupe_preserve_order(values: Iterable[str]) -> list[str]:
    seen = set()
    out: list[str] = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            out.append(value)
    return out

PHONE_EXCLUDED_PATTERNS = (
    re.compile(r"^\d{4}-\d{2}-\d{2}$"),
    re.compile(r"^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$"),
)
PHONE_EXCLUDED_SUBSTRINGS = (
    re.compile(r"\d{4}-\d{2}-\d{2}"),
    re.compile(r"\d{1,2}[/-]\d{1,2}[/-]\d{2,4}"),
)
PHONE_CODE_SUFFIX_RE = re.compile(r"-\d{2,}$")
PHONE_EXCLUDED_VALUES = {
    "+84914261828",
}


def normalize_phone(phone: str) -> str:
    compact = re.sub(r"[\s.]+", " ", phone).strip(" .,:;()")
    compact = re.sub(r"^\+(\d{1,3})\)", r"+\1 ", compact)
    compact = re.sub(r"^\+?(\d{1,3})[\s-]+", r"+\1 ", compact)
    return compact


def is_allowed_phone(phone: str) -> bool:
    compact = normalize_phone(phone)
    if not compact:
        return False
    if any(pattern.fullmatch(compact) for pattern in PHONE_EXCLUDED_PATTERNS):
        return False
    if any(pattern.search(compact) for pattern in PHONE_EXCLUDED_SUBSTRINGS):
        return False
    if PHONE_CODE_SUFFIX_RE.search(compact):
        return False
    digits = re.sub(r"\D", "", compact)
    if digits in {"84914261828"}:
        return False
    if len(digits) < 10 or len(digits) > 15:
        return False
    return compact.startswith("+")


def filter_allowed_phones(phones: Iterable[str]) -> list[str]:
    allowed: list[str] = []
    for phone in phones:
        compact = normalize_phone(phone)
        if is_allowed_phone(compact):
            digits = re.sub(r"\D", "", compact)
            if compact.startswith("+"):
                allowed.append(f"+{digits}")
    return dedupe_preserve_order(allowed)


# reviewed: get email
def extract_emails_from_text(text: str) -> list[str]:
    emails = set()
    for match in EMAIL_RE.findall(text):
        email = match.strip(".,;:()[]{}<>\"' ").lower()
        if len(email) <= 254:
            if email.rsplit("@", 1)[-1] in EXCLUDED_EMAIL_DOMAINS:
                continue
            emails.add(email)
    return sorted(emails)


# reviewed: get phone number
def extract_phones_from_text(text: str) -> list[str]:
    phones: list[str] = []
    for match in PHONE_RE.findall(text):
        compact = re.sub(r"\s+", " ", match).strip(" .,:;()")
        digits = re.sub(r"\D", "", compact)
        if len(digits) < 7 or len(digits) > 16:
            continue
        phones.append(compact)
    return dedupe_preserve_order(phones)


# reviewed get href links from html
def extract_links(html: str, base_url: str) -> list[str]:
    links: list[str] = []
    for href in HREF_RE.findall(html):
        full = normalize_url(base_url, href)
        if full.startswith("http://") or full.startswith("https://"):
            links.append(clean_url(full))
    return dedupe_preserve_order(links)



# guess the main page of targets
def extract_homepage_url(listing_html: str, listing_url: str) -> str:
    candidates = extract_links(listing_html, listing_url)

    preferred: list[str] = []
    fallback: list[str] = []
    for url in candidates:
        parsed = urlparse(url)
        path = parsed.path.lower()
        netloc = parsed.netloc.lower()
        if any(hint in path for hint in WEBSITE_PATH_HINTS):
            preferred.append(url)
            continue
        if parsed.path in ("", "/") and "." in netloc:
            fallback.append(url)
            continue
        fallback.append(url)

    ordered = dedupe_preserve_order(preferred + fallback)
    return ordered[0] if ordered else ""


# reviewed pick contact/about/support like page
def extract_candidate_links(html: str, base_url: str) -> list[str]:
    candidates: list[str] = []
    for link in extract_links(html, base_url):
        if not same_site(base_url, link):
            continue
        path = urlparse(link).path.lower()
        if any(hint in path for hint in CONTACT_PATH_HINTS):
            candidates.append(link)
    return dedupe_preserve_order(candidates)


# extract mail and phone from main page!!! changed once!!!
def extract_contact_info(html: str) -> tuple[list[str], list[str]]:
    text = strip_html(html)
    emails = extract_emails_from_text(html)
    emails.extend(m.lower() for m in MAILTO_RE.findall(html) if m.lower().rsplit("@", 1)[-1] not in EXCLUDED_EMAIL_DOMAINS)
    # Priority: if a Zalo/WhatsApp-tagged tel: link exists, use it first.
    # If it is filtered out, fall back to the general extraction path.
    zalo_matches = ZALO_TEL_RE.findall(html)
    phones = filter_allowed_phones(normalize_phone(z) for z in zalo_matches) if zalo_matches else []
    if not phones:
        phone_candidates = []
        for raw_tel in TEL_RE.findall(html):
            phone_candidates.append(normalize_phone(raw_tel))
        phone_candidates.extend(extract_phones_from_text(text))
        phones = filter_allowed_phones(phone_candidates)
    return dedupe_preserve_order(emails), dedupe_preserve_order(phones)


# not reviewed: only activate when listing dont catch any email 
def crawl_site_for_contact_info(homepage_url: str, max_pages: int = 4) -> ContactInfo:
    if not homepage_url:
        return ContactInfo("", [], [], [], "homepage not found on listing page")

    notes: list[str] = []
    pages: list[PageFetch] = []

    try:
        homepage_html = fetch_url(homepage_url)
    except (HTTPError, URLError, TimeoutError, ValueError, OSError) as exc:
        return ContactInfo(homepage_url, [], [], [homepage_url], f"homepage fetch failed: {exc}")

    pages.append(PageFetch(homepage_url, homepage_html))
    for link in extract_candidate_links(homepage_html, homepage_url)[: max_pages - 1]:
        try:
            pages.append(PageFetch(link, fetch_url(link)))
        except Exception as exc:  # pragma: no cover - network dependent
            notes.append(f"{link}: {type(exc).__name__}")

    emails: list[str] = []
    phones: list[str] = []
    for page in pages:
        page_emails, page_phones = extract_contact_info(page.html)
        emails.extend(page_emails)
        phones.extend(page_phones)

    emails = dedupe_preserve_order(emails)
    phones = filter_allowed_phones(phones)
    if not emails and not phones:
        notes.append("no contact info found on homepage/contact pages")
    return ContactInfo(homepage_url, emails, phones, [page.url for page in pages], "; ".join(notes) if notes else "ok")


# reviewed: main function!!! only reviewed listing exist way
def scrape_lead(lead: Lead, max_pages: int = 4) -> ContactInfo:
    if not lead.listing_url:
        return ContactInfo("", [], [], [], "no listing url")

    try:
        listing_html = fetch_url(lead.listing_url)
    except (HTTPError, URLError, TimeoutError, ValueError, OSError) as exc:
        return ContactInfo("", [], [], [lead.listing_url], f"listing fetch failed: {exc}")

    listing_emails, listing_phones = extract_contact_info(listing_html)
    homepage_url = extract_homepage_url(listing_html, lead.listing_url)
    note_parts: list[str] = []
    title_match = TITLE_RE.search(listing_html)
    if title_match:
        note_parts.append(f"listing title: {re.sub(r'\s+', ' ', title_match.group(1)).strip()}")
    if listing_emails or listing_phones:
        note_parts.append("contact info found on listing page")

    emails = list(listing_emails)
    phones = list(listing_phones)
    source_urls = [lead.listing_url]
    if not emails and not phones and homepage_url:
        site_result = crawl_site_for_contact_info(homepage_url, max_pages=max_pages)
        emails = dedupe_preserve_order(emails + site_result.emails)
        phones = dedupe_preserve_order(phones + site_result.phones)
        source_urls = dedupe_preserve_order(source_urls + site_result.source_urls)
        if site_result.notes:
            note_parts.append(site_result.notes)
    elif homepage_url:
        note_parts.append("homepage skipped because listing already had contact info")

    if not emails and not phones:
        note_parts.append("no email or phone found")

    return ContactInfo(homepage_url, emails, phones, source_urls, "; ".join(dedupe_preserve_order(note_parts)))


# reviewed import EmailMessage!
def build_message(sender: str, recipient: str, subject: str, body: str, reply_to: str | None = None) -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = subject
    if reply_to:
        msg["Reply-To"] = reply_to
    msg.set_content(body)
    return msg


# reviewed: SMTP sent, include SSL and STARTTLS way
def send_email(
    host: str,
    port: int,
    username: str,
    password: str,
    message: EmailMessage,
    use_ssl: bool,
    use_starttls: bool,
) -> None:
    context = ssl.create_default_context()
    if use_ssl:
        with smtplib.SMTP_SSL(host, port, context=context, timeout=30) as smtp:
            smtp.login(username, password)
            smtp.send_message(message)
        return

    with smtplib.SMTP(host, port, timeout=30) as smtp:
        smtp.ehlo()
        if use_starttls:
            smtp.starttls(context=context)
            smtp.ehlo()
        smtp.login(username, password)
        smtp.send_message(message)


# reviewed: read email temple!!!
# Subject: Inquiry about your business

# Hello {company},

# I found your listing and would like to contact you regarding your services.
# If possible, please reply to this email or share the best contact person.

# Best regards,
# {sender_name}
#
# you should use in cmd: 'python -m src.sn_automail.cli --sender-name "Your Name"'
#
def load_template(path: Path | None, fallback_subject: str, fallback_body: str) -> tuple[str, str]:
    if not path:
        return fallback_subject, fallback_body
    content = path.read_text(encoding="utf-8")
    subject = fallback_subject
    body = content
    if content.startswith("Subject:"):
        lines = content.splitlines()
        subject = lines[0].split(":", 1)[1].strip() or fallback_subject
        body = "\n".join(lines[1:]).lstrip("\n")
    return subject, body


# reviewed
def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Scrape contact info from a workbook and optionally send outreach emails.")
    parser.add_argument("--input", type=Path, help="Input workbook path. Defaults to the newest .xlsx in the project.")
    parser.add_argument("--output", type=Path, help="Output workbook path. Defaults to ./output/<name>_enriched.xlsx")
    parser.add_argument("--template", type=Path, help="UTF-8 text file. If it starts with 'Subject:' the first line is used as subject.")
    parser.add_argument("--dry-run", action="store_true", help="Only scrape and prepare output; do not send mail.")
    parser.add_argument("--send", action="store_true", help="Actually send mail via SMTP.")
    parser.add_argument("--limit", type=int, default=0, help="Process only the first N leads. 0 means all.")
    parser.add_argument("--delay", type=float, default=1.2, help="Delay between page fetches and sends, in seconds.")
    parser.add_argument("--max-pages", type=int, default=4, help="Max website contact pages to inspect per lead.")
    parser.add_argument("--subject", default="Business inquiry", help="Default email subject if no template is provided.")
    parser.add_argument("--body", default="Hello {company},\n\nWe would like to get in touch regarding your products and potential cooperation.\n\nBest regards,\n{sender_name}", help="Default email body template.")
    parser.add_argument("--smtp-host", default=os.getenv("SMTP_HOST", ""), help="SMTP server host.")
    parser.add_argument("--smtp-port", type=int, default=int(os.getenv("SMTP_PORT", "587")), help="SMTP server port.")
    parser.add_argument("--smtp-user", default=os.getenv("SMTP_USER", ""), help="SMTP username.")
    parser.add_argument("--smtp-pass", default=os.getenv("SMTP_PASS", ""), help="SMTP password.")
    parser.add_argument("--smtp-ssl", action="store_true", default=os.getenv("SMTP_SSL", "0") == "1", help="Use SMTP over SSL.")
    parser.add_argument("--smtp-starttls", action="store_true", default=os.getenv("SMTP_STARTTLS", "1") == "1", help="Use STARTTLS when not using SSL.")
    parser.add_argument("--sender", default=os.getenv("MAIL_FROM", ""), help="From address. Defaults to SMTP user if empty.")
    parser.add_argument("--reply-to", default=os.getenv("MAIL_REPLY_TO", ""), help="Optional reply-to address.")
    parser.add_argument("--sender-name", default=os.getenv("MAIL_SENDER_NAME", ""), help="Used by the body template.")
    parser.add_argument("--csv-log", type=Path, help="Optional CSV log of discovered contacts and send status.")
    parser.add_argument("--contacts-csv", type=Path, help="Optional compact contacts CSV. Defaults to ./output/<name>_contacts.csv")
    args = parser.parse_args(argv)

    root = Path.cwd()
    input_path = args.input or find_input_workbook(root)
    wb, leads, headers, sheet_name = read_leads(input_path)

    if args.limit and args.limit > 0:
        leads = leads[: args.limit]

    out_dir = args.output.parent if args.output else root / "output"
    out_dir.mkdir(parents=True, exist_ok=True)
    output_path = args.output or out_dir / f"{input_path.stem}_enriched.xlsx"
    contacts_csv_path = args.contacts_csv or out_dir / f"{input_path.stem}_contacts.csv"

    ws = wb[sheet_name]
    homepage_col = headers.get("Homepage_URL")
    email_col = headers.get("Discovered_Emails")
    phone_col = headers.get("Discovered_Phones")
    source_col = headers.get("Contact_Source_URLS")
    status_col = headers.get("Contact_Scrape_Status")
    send_col = headers.get("Email_Send_Status")

    # reviewed: If the output column does not exist yet, add it to the right side of the original table to facilitate the direct re-entry of the results.
    next_col = ws.max_column + 1
    if homepage_col is None:
        homepage_col = next_col
        ws.cell(1, homepage_col, "Homepage_URL")
        next_col += 1
    if email_col is None:
        email_col = next_col
        ws.cell(1, email_col, "Discovered_Emails")
        next_col += 1
    if phone_col is None:
        phone_col = next_col
        ws.cell(1, phone_col, "Discovered_Phones")
        next_col += 1
    if source_col is None:
        source_col = next_col
        ws.cell(1, source_col, "Contact_Source_URLS")
        next_col += 1
    if status_col is None:
        status_col = next_col
        ws.cell(1, status_col, "Contact_Scrape_Status")
        next_col += 1
    if send_col is None:
        send_col = next_col
        ws.cell(1, send_col, "Email_Send_Status")

    sender = args.sender or args.smtp_user
    if not sender and args.send:
        raise ValueError("Provide --sender or SMTP_USER before sending mail.")

    subject, body_template = load_template(args.template, args.subject, args.body)
    csv_rows: list[dict[str, str]] = []
    contact_rows: list[dict[str, str]] = []
    total_found = 0
    total_sent = 0

    # reviewed: The main loop processes each customer one by one: it captures contact information, writes it to Excel, records it in CSV format, and sends an email if necessary.
    for idx, lead in enumerate(leads, start=1):
        contact = scrape_lead(lead, max_pages=args.max_pages)
        emails_str = ", ".join(contact.emails)
        phones_str = " | ".join(contact.phones)
        sources_str = " | ".join(contact.source_urls)
        ws.cell(lead.row, homepage_col, contact.homepage_url)
        ws.cell(lead.row, email_col, emails_str)
        ws.cell(lead.row, phone_col, phones_str)
        ws.cell(lead.row, source_col, sources_str)
        ws.cell(lead.row, status_col, contact.notes)
        send_status = "no email"

        if contact.emails:
            total_found += len(contact.emails)
            if args.send and not args.dry_run:
                recipient = contact.emails[0]
                msg_body = body_template.format(
                    company=lead.company,
                    country=lead.country,
                    category=lead.category,
                    sender_name=args.sender_name or sender,
                    listing_url=lead.listing_url,
                    homepage_url=contact.homepage_url,
                    phones=phones_str,
                )
                message = build_message(sender, recipient, subject, msg_body, args.reply_to or None)
                send_email(
                    host=args.smtp_host,
                    port=args.smtp_port,
                    username=args.smtp_user,
                    password=args.smtp_pass,
                    message=message,
                    use_ssl=args.smtp_ssl,
                    use_starttls=args.smtp_starttls,
                )
                send_status = f"sent to {recipient}"
                total_sent += 1
            else:
                send_status = f"dry-run candidate: {contact.emails[0]}"

        ws.cell(lead.row, send_col, send_status)
        csv_rows.append(
            {
                "row": str(lead.row),
                "company": lead.company,
                "listing_url": lead.listing_url,
                "homepage_url": contact.homepage_url,
                "emails": emails_str,
                "phones": phones_str,
                "scrape_status": contact.notes,
                "send_status": send_status,
            }
        )
        contact_rows.append(
            {
                "index": lead.company or str(idx),
                "email": emails_str,
                "phone": phones_str,
            }
        )

        print(f"[{idx}/{len(leads)}] {lead.company or lead.listing_url} -> {send_status}")
        time.sleep(max(args.delay, 0.0))

    wb.save(output_path)

    # reviewed: The detailed log CSV file is optional. The contact CSV file is a fixed output and is convenient for subsequent filtering or import.
    if args.csv_log:
        with args.csv_log.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=list(csv_rows[0].keys()) if csv_rows else ["row", "company", "listing_url", "homepage_url", "emails", "phones", "scrape_status", "send_status"],
            )
            writer.writeheader()
            writer.writerows(csv_rows)

    with contacts_csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["index", "email", "phone"])
        writer.writeheader()
        writer.writerows(contact_rows)

    print(f"saved workbook: {output_path}")
    print(f"saved contacts csv: {contacts_csv_path}")
    print(f"emails found: {total_found}")
    if args.send and not args.dry_run:
        print(f"emails sent: {total_sent}")
    else:
        print("send mode: dry-run")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


