# SN AutoMail

SN AutoMail 是一个用于处理潜在客户 Excel 表的 Python 工具。它可以读取客户列表，访问列表页和官网联系页，提取邮箱/电话，写回新的 Excel，并可选择通过 SMTP 发送开发邮件。

项目同时提供命令行和 Tkinter 桌面程序。桌面程序适合日常操作，命令行适合批处理和调试。

## 功能

- 读取包含 `Company`、`Country`、`Category`、`Listing_URL`、`Contact_Method` 的 `.xlsx` 工作簿
- 从 listing 页面提取邮箱和电话
- 在需要时继续访问官网、contact、about、support 等页面
- 输出增强后的 Excel：`<input_name>_enriched.xlsx`
- 输出联系人 CSV：`<input_name>_contacts.csv`
- 可选输出详细运行日志 CSV
- 可选通过 SMTP 发送邮件
- 提供 Tkinter 桌面界面和 PyInstaller 打包配置

## 项目结构

```text
src/sn_automail/
  cli.py          # 抓取、导出、SMTP 发送核心逻辑和命令行入口
  gui.py          # Tkinter 桌面程序
  __main__.py     # python -m sn_automail 入口
packaging/
  build.ps1       # Windows 打包脚本
  sn-automail-gui.spec

data/raw/         # 建议放输入 Excel
output/           # 默认输出目录，已被 .gitignore 忽略
```

## 安装

建议使用 Python 3.11 或更高版本。

```powershell
cd F:\_cache\SN_autoMail01
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e .
```

如果只是运行源码，依赖只有 `openpyxl`。Tkinter 通常随 Windows 版 Python 一起安装。

## 输入文件

把源 Excel 放在 `data/raw/`，或者运行时手动选择/传入路径。

第一行必须包含这些列名：

- `Company`
- `Country`
- `Category`
- `Listing_URL`
- `Contact_Method`

程序会在输出 Excel 中自动追加以下列：

- `Homepage_URL`
- `Discovered_Emails`
- `Discovered_Phones`
- `Contact_Source_URLS`
- `Contact_Scrape_Status`
- `Email_Send_Status`

## 启动桌面程序

开发环境中运行：

```powershell
python -m sn_automail.gui
```

如果已通过 `pip install -e .` 安装，也可以运行：

```powershell
sn-automail-gui
```

桌面程序默认勾选 `Dry run`，表示只抓取和生成文件，不发送邮件。需要真实发送时，同时配置 SMTP 信息并勾选 `Send mail`。

## 命令行用法

只抓取前 10 条，不发送邮件：

```powershell
python -m sn_automail --input data\raw\leads.xlsx --dry-run --limit 10
```

指定输出文件和日志：

```powershell
python -m sn_automail `
  --input data\raw\leads.xlsx `
  --output output\leads_enriched.xlsx `
  --contacts-csv output\leads_contacts.csv `
  --csv-log output\leads_log.csv `
  --dry-run
```

使用模板并发送邮件：

```powershell
python -m sn_automail `
  --input data\raw\leads.xlsx `
  --template templates\outreach.txt `
  --sender me@example.com `
  --sender-name "Alex Wang" `
  --smtp-host smtp.example.com `
  --smtp-port 587 `
  --smtp-user me@example.com `
  --smtp-pass "your-app-password" `
  --send
```

模板文件必须是 UTF-8 文本。第一行可以写主题：

```text
Subject: Business inquiry

Hello {company},

We would like to get in touch regarding your products and potential cooperation.

Best regards,
{sender_name}
```

正文可用变量包括：`{company}`、`{country}`、`{category}`、`{sender_name}`、`{listing_url}`、`{homepage_url}`、`{phones}`。

## SMTP 配置

SMTP 参数可以在界面里填写，也可以通过命令行参数或环境变量提供。

常用环境变量：

- `SMTP_HOST`
- `SMTP_PORT`
- `SMTP_USER`
- `SMTP_PASS`
- `SMTP_SSL`
- `SMTP_STARTTLS`
- `MAIL_FROM`
- `MAIL_REPLY_TO`
- `MAIL_SENDER_NAME`

不要把真实邮箱密码、授权码或 token 提交到仓库。建议使用邮箱服务商提供的 app password。

## 打包 Windows 桌面程序

项目提供 PyInstaller 配置。首次打包会安装 PyInstaller。

```powershell
cd F:\_cache\SN_autoMail01
powershell -ExecutionPolicy Bypass -File .\packaging\build.ps1 -Clean
```

打包产物：

```text
dist\SN AutoMail.exe
```

也可以手动执行：

```powershell
python -m pip install -e . pyinstaller
pyinstaller packaging\sn-automail-gui.spec --clean --noconfirm
```

## 常见问题

`No .xlsx file found`：项目根目录和 `data/raw/` 都没有 Excel。请放入文件，或在界面/命令行指定输入路径。

`Missing expected columns`：Excel 第一行缺少必需列名。请确认列名大小写和下划线完全一致。

抓取不到邮箱：目标网站可能没有公开邮箱、页面需要 JavaScript、阻止爬虫访问，或联系信息在图片/表单里。

发送失败：检查 SMTP 主机、端口、用户名、授权码、SSL/STARTTLS 设置。多数邮箱需要 app password，不能直接使用登录密码。

GUI 无响应：抓取和发送在后台线程执行；如果网络超时较多，日志更新会变慢。可以先用 `--limit 1` 或界面中的 Limit 做小批量测试。

## 合规提示

发送开发邮件前，请确认收件来源、内容和退订/联系规则符合目标市场的法律要求以及邮箱服务商政策。建议先使用 dry-run 检查输出，再进行小批量发送测试。
