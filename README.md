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







## 文件放置位置
输入 Excel：默认从项目根目录下最新的 .xlsx 找
也会回退到 data/raw/
你也可以用 --input 手动指定任意路径

邮件模板：你自己放一个 UTF-8 文本文件，路径用 --template 传入
不要求固定目录

输出 Excel：默认写到 output/<input_name>_enriched.xlsx
如果传 --output，就写到你指定的位置

联系人 CSV：默认写到 output/<input_name>_contacts.csv
如果传 --contacts-csv，就写到你指定的位置

详细日志 CSV：只有传 --csv-log 时才输出
路径由你指定

项目里的默认目录：data/raw/ 放输入工作簿
output/ 放生成结果



## 命令行参数
main() 支持这些输入参数：
--input <path>：输入的 Excel 文件路径。没传时，会自动找当前目录下最新的 .xlsx。
--output <path>：输出的 Excel 文件路径。没传时，默认写到 ./output/<input_name>_enriched.xlsx。
--template <path>：邮件模板文本文件，UTF-8 编码。第一行如果是 Subject:，会作为邮件标题。
--dry-run：只抓取和生成结果，不真正发邮件。
--send：真正通过 SMTP 发送邮件。
--limit <n>：只处理前 n 条 lead。0 表示全部处理。
--delay <seconds>：每条之间的等待时间，默认 1.2 秒。
--max-pages <n>：每个客户站点最多再抓几个联系页，默认 4。
--subject <text>：没有模板时使用的默认邮件标题。
--body <text>：没有模板时使用的默认邮件正文。
--smtp-host <host>：SMTP 服务器地址。
--smtp-port <port>：SMTP 端口，默认 587。
--smtp-user <user>：SMTP 登录用户名。
--smtp-pass <pass>：SMTP 登录密码。
--smtp-ssl：使用 SMTP SSL。
--smtp-starttls：使用 STARTTLS，默认开启。
--sender <email>：发件人邮箱地址。没有传时，默认用 --smtp-user。
--reply-to <email>：可选的回复地址。
--sender-name <name>：正文模板里 {sender_name} 的值。
--csv-log <path>：可选的详细 CSV 日志输出。
--contacts-csv <path>：可选的简版联系人 CSV 输出。
输出结果
程序会生成这些输出：
Enriched Excel：在原表基础上新增 Homepage_URL、Discovered_Emails、Discovered_Phones、Contact_Source_URLS、Contact_Scrape_Status、Email_Send_Status
Contacts CSV：index,email,phone
可选详细日志 CSV：包含抓取状态和发送状态
示例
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
如果你只是想先抓取、不发送邮件，可以改成：
python -m src.sn_automail.cli --input data/leads.xlsx --dry-run
