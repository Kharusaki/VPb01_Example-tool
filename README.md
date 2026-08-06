# X5 Club Receipts → Excel Budget

> A self-contained Windows tool that turns your **X5 Club** purchase history (Pyatёrochka, Perekrёstok and other X5 Retail Group chains) into a single, formula-driven Excel workbook with an interactive dashboard.

The parser **logs into your X5 Club account itself** in a dedicated Edge profile, picks the reporting period, waits for the SMS login, and exports every receipt into one `бюджет.xlsx` file. No JSON imports, no manual file handling, no macros.

> Published as an **example / portfolio project** — a standalone copy of a personal family expense tracker. No real data, credentials or browser profiles are shipped: all generated files (`*.xlsx`, `.data/`) are git-ignored.

---

## Why this exists

X5 Club stores your receipts, but there is no way to get a meaningful overview of *where the money goes*. Instead of exporting and merging dozens of files, this tool:

1. opens your order history automatically,
2. downloads every check for the chosen period,
3. categorizes each item, and
4. writes it all into one workbook with **live formulas and native charts** — a mini expense dashboard you can keep filtering and restyling like any Excel file.

## Features

- **Automated login** — the parser drives Edge over CDP, opens X5 Club and **waits while you log in** (phone + SMS code). The session is kept in a persistent browser profile, so you log in again only when it expires.
- **Period presets** — `12 мес`, `6 мес`, `3 мес`, `1 мес`, `30 дн`, `7 дн`, or a **custom date range** picked right in Excel. Date fields unlock and turn **green** as soon as «Свои даты» is selected (conditional formatting, no macros).
- **Smart categorization** — every item is classified as `food`, `non-food` or `alcohol`; food items are further split into **subcategories** (vegetables, dairy, cheese, meat & poultry, fish, bread, drinks, …).
- **One-file output** — checks, positions, summary and dashboard live in a single workbook. Every number is a **live Excel formula** (`SUMIF`, `COUNTIF`, `=` references), so totals recalculate as data changes.
- **Interactive dashboard** — native Excel charts, clickable and editable:
  - spending per day — **line chart** (amounts in ₽ on the axis);
  - share of spending by category — **pie chart**;
  - “what's inside Food” — **pie chart** of food subcategories;
  - top products by total — **bar chart**;
  - KPI block: total, per-category totals, number of checks, and the most frequently bought product of the period.
- **Macro-free buttons** — buttons in the workbook are plain hyperlinks to `.bat` launchers, keeping the file portable and safe.
- **Worry-free runs** — a PowerShell helper saves and closes `бюджет.xlsx` automatically before writing, so you don't have to remember to close it (Windows locks open files).

## Getting started

### Prerequisites

- Windows 10 / 11
- Python 3.11+ (3.12 recommended)
- Microsoft Edge (installed)
- An X5 Club account (phone number)

### Installation

```powershell
git clone https://github.com/Kharusaki/VPb01_Example-tool.git
cd VPb01_Example-tool

# create a virtual environment (first run only)
python -m venv venv
venv\Scripts\activate

# install dependencies
pip install -r requirements.txt
```

> No Playwright browser binaries are downloaded — the tool connects to your system Edge through the Chrome DevTools Protocol.

### Usage

1. **Create the template** — double-click `создать_шаблон.bat` (or run `python create_template.py`). `бюджет.xlsx` opens on the start page.
2. **Choose the period** — pick a preset from the dropdown, or select **«Свои даты»** and enter a date range.
3. **Run the parser** — press **«▶ Выгрузить чеки»** in the workbook (or run `выгрузить_чеки.bat`).
4. **Log in** — an Edge window opens on the X5 Club login page. Enter your phone and the SMS code; the parser waits and continues on its own.
5. **Read the report** — reopen `бюджет.xlsx` and open the **Дашборд** tab.

**Reset** everything to a clean template with **«🗑 Обнулить данные»** (or `сбросить_данные.bat`).

**Start from a fresh login** with `python main.py --fresh` (closes Edge and deletes the stored profile).

## How it works

```
X5 Club website ──> Playwright + Edge/CDP ──> receipts (order API)
                                                   │
                                                   ▼
                             бюджет.xlsx ──────────┤
                             ├─ Меню      start page, settings, status
                             ├─ Чеки      one check per row
                             ├─ Позиции   one item per row (+ food subcategory)
                             ├─ Сводка    totals by category / store
                             └─ Дашборд   live formulas + native charts
```

The dashboard never hard-codes numbers: each value is either a live formula (e.g. `=SUMIF('Позиции'!…)`) or a reference to the summary sheet, and every chart is a native Excel chart object — click, filter and restyle them as usual.

## Project structure

```
.
├── main.py                  # entry point — parsing pipeline
├── create_template.py       # build an empty бюджет.xlsx template
├── reset_data.py            # reset to a clean template (button action)
├── parser/
│   ├── budget.py            # start page: dropdown, validation, conditional formatting
│   ├── x5_automation.py     # browser automation (Edge/CDP, calendar picker)
│   ├── x5_orders.py         # X5 order payload → receipt structure
│   ├── receipt_parser.py    # categorization, food subcategories, line math
│   ├── excel_out.py         # «Чеки» / «Позиции» / «Сводка» sheets
│   └── dashboard.py         # «Дашборд» sheet: formulas + charts
├── создать_шаблон.bat       # create the template (double-click)
├── выгрузить_чеки.bat       # run the parser (double-click)
├── сбросить_данные.bat      # reset data (double-click)
├── _excel_close.ps1         # save & close бюджет.xlsx before writing
├── requirements.txt
└── README.md
```

## Tech stack

| Layer        | Technology                                                        |
| ------------ | ----------------------------------------------------------------- |
| Language     | Python 3.12                                                       |
| Browser      | Playwright (sync API) over CDP — drives system Edge, no downloads |
| Excel        | openpyxl — formulas, line/pie/bar charts, data validation, CF     |
| Launchers    | PowerShell + `.bat` — “close Excel” helper and run buttons        |

## Security & privacy

- Your login session lives in `.data/x5club-edge-profile/` — **git-ignored**, it never leaves your machine.
- No credentials are stored or committed; you type your phone and SMS code whenever the profile expires.
- Generated workbooks (`*.xlsx`) are git-ignored — the repository ships no personal purchase data.

## License

[MIT](LICENSE)
