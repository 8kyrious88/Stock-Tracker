# Stock Tracker

A small Python automation that reads a stock workbook in Excel, finds products running low and emails a daily low-stock alert in HTML.

It was built to replace a manual daily check of a warehouse stock spreadsheet. It runs unattended on a schedule (cron / Task Scheduler) and emails the traceback if something breaks.

## What it does

1. Picks this financial year's workbook automatically (April–March, e.g. `... 2026_27.xlsx`).
2. Finds the columns by **header name**, so inserting or moving columns doesn't break it.
3. Flags a product as low when **stock ≤ average monthly usage** or **stock ≤ reorder threshold**.
4. Collects messy cells (`TBC`, `#DIV/0!`, blanks) into a *Remarks* list instead of crashing.
5. Sends an HTML email with a plain-text fallback through Gmail SMTP. The app password is kept in the OS keychain (`keyring`), not in a file.
6. If anything fails, it appends the error to `error.txt` and emails the error report.

## Try it in 30 seconds (no email account needed)

```bash
git clone https://github.com/<your-username>/stock-tracker.git
cd stock-tracker
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt

python main.py --dry-run --file sample_data/sample_stock.xlsx
```

Example output:

```
Stock low stock – 28 Nov 2026 (14 items)
Low-stock items:
- Chili Sauce 12x340g: stock:1503, average:1547.70, threshold:300
- Oyster Sauce 12x510g: stock:1181, average:1206.80, threshold:1000
...
Remarks:
Fish Balls 40x500g: stock balance is 'TBC', not a number
Rice Crackers 24x150g: average is '#DIV/0!', not a number

HTML preview written to output/report.html
```

Open `output/report.html` to see the email as the recipient would see it.

The sample workbook is fictional data. Recreate it with `python sample_data/generate_sample.py`.

## Expected workbook layout

| Row | Content |
|-----|---------|
| 1–2 | Title (ignored) |
| 3   | Headers: `Product`, monthly columns…, `Stock bal`, `Average`, `Wilson's Threshold` |
| 4+  | One product per row |

The sheet name, header row and all column names can be changed in `config.ini`.

## Real use: sending email

1. `cp config.example.ini config.ini` and fill in the folder, file-name pattern and email addresses.
2. Create a [Gmail app password](https://myaccount.google.com/apppasswords) and save it to your keychain:
   ```bash
   python set_password.py
   ```
3. Run `python main.py`, or schedule it, e.g. weekdays at 9am with cron:
   ```
   0 9 * * 1-5 cd /path/to/stock-tracker && .venv/bin/python main.py
   ```

`config.ini`, `Data/`, `output/` and `error.txt` are git-ignored, so private data and addresses stay out of the repo.

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

## Tech

Python 3.12+ · openpyxl · smtplib / email · keyring · pytest
