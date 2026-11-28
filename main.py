"""Stock Tracker: read a stock workbook, find low-stock items, email an alert.

Run `python main.py --dry-run --file sample_data/sample_stock.xlsx` to try it
without any email credentials; the report is written to output/report.html.
"""
import argparse
import configparser
import smtplib
import sys
import traceback
from datetime import date, datetime
from email.message import EmailMessage
from html import escape
from pathlib import Path

import openpyxl

SERVICE = "stock-tracker"
SMTP_HOST, SMTP_PORT = "smtp.gmail.com", 587

# Defaults match the original workbook layout; each can be overridden in config.ini.
DEFAULTS = {
    "sheet_name": "STOCK",
    "header_row": "3",
    "product_column": "Product",
    "stock_column": "Stock bal",
    "average_column": "Average",
    "threshold_column": "Wilson's Threshold",
    "report_name": "Stock",
    "cc_email": "",
}


def app_dir():
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parent


def load_settings(ini_path: Path | None = None):
    ini_path = ini_path or app_dir() / "config.ini"
    cfg = configparser.ConfigParser(interpolation=None)
    if not cfg.read(ini_path, encoding="utf-8"):
        raise FileNotFoundError(
            f"Config file not found: {ini_path} (copy config.example.ini to config.ini)"
        )
    # Accept [tracker] (documented) or the first section (older configs).
    name = "tracker" if cfg.has_section("tracker") else cfg.sections()[0]
    section = cfg[name]
    get = lambda key: section.get(key, fallback=DEFAULTS.get(key))
    return {
        "folder_path": section["stock_folder"],
        "file_name_pattern": section["file_name_pattern"],
        "from": section.get("sender_email", fallback=""),
        "send_to": section.get("recipient_email", fallback=""),
        "cc": get("cc_email"),
        "sheet_name": get("sheet_name"),
        "header_row": int(get("header_row")),
        "columns": {
            "product": get("product_column"),
            "stock": get("stock_column"),
            "average": get("average_column"),
            "threshold": get("threshold_column"),
        },
        "report_name": get("report_name"),
    }


def default_columns():
    return {
        "product": DEFAULTS["product_column"],
        "stock": DEFAULTS["stock_column"],
        "average": DEFAULTS["average_column"],
        "threshold": DEFAULTS["threshold_column"],
    }


def fy_label(d: date):
    """Financial year label (April–March), e.g. 15 Nov 2026 -> '2026_27'."""
    if d.month <= 3:
        start, end = d.year - 1, d.year % 100
    else:
        start, end = d.year, (d.year + 1) % 100
    return f"{start}_{end:02d}"


def find_col(headers: list, wanted: str):
    normalized = [str(h).strip().lower() if h is not None else "" for h in headers]
    try:
        return normalized.index(wanted.strip().lower())
    except ValueError:
        raise ValueError(f"Column '{wanted}' not found in header row. Found: {headers}")


def read_stock(path, sheet_name="STOCK", header_row=3, columns=None):
    columns = columns or default_columns()
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[header_row]]
    idx = {key: find_col(headers, wanted) for key, wanted in columns.items()}
    stock_details, problems = [], []

    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        product_name = row[idx["product"]]
        if product_name is None:
            continue
        values = {k: row[idx[k]] for k in ("stock", "average", "threshold")}
        bad = next((k for k, v in values.items() if not isinstance(v, (int, float))), None)
        if bad:
            label = {"stock": "stock balance", "average": "average", "threshold": "threshold"}[bad]
            problems.append(f"{product_name}: {label} is {values[bad]!r}, not a number")
        else:
            stock_details.append(
                (product_name, values["stock"], values["average"], values["threshold"])
            )
    return stock_details, problems


def find_low_items(stock_details: list):
    """Items at or below their monthly average usage or their reorder threshold,
    sorted by stock balance (highest first)."""
    low = [
        (name, stock, avg, th)
        for name, stock, avg, th in stock_details
        if stock <= avg or stock <= th
    ]
    return sorted(low, key=lambda o: o[1], reverse=True)


def build_plain_text(low_in_stock_items: list, problems: list):
    remarks = ["Remarks:", *problems] if problems else []
    remarks_text = "\n".join(remarks)
    if low_in_stock_items:
        lines = [
            f"- {name}: stock:{stk}, average:{avg:.2f}, threshold:{thr}"
            for name, stk, avg, thr in low_in_stock_items
        ]
        body = "Low-stock items:\n" + "\n".join(lines)
    else:
        body = "No low-in-stock item. All's good."
    return f"Your email app can't show HTML. {body}\n\n{remarks_text}"


def build_html(low_in_stock_items: list, problems: list):
    lines = []
    problem_html_list = []
    if problems:
        problem_html_list.append("<h3>Remarks:</h3>\n<ul>")
        problem_html_list.extend(f"<li>{escape(str(p))}</li>" for p in problems)
        problem_html_list.append("</ul>")
    if low_in_stock_items:
        lines.append(
            "<table border='1' cellpadding='4'>\n"
            "<tr><th>Item</th><th>Stock Balance</th><th>Average</th><th>Threshold</th></tr>"
        )
        for name, stock, avg, th in low_in_stock_items:
            lines.append(
                f"<tr><td>{escape(str(name))}</td><td>{stock}</td>"
                f"<td>{avg:.2f}</td><td>{th:.0f}</td></tr>"
            )
        lines.append("</table>")
        lines.extend(problem_html_list)
    else:
        lines.extend(problem_html_list)
        lines.append("<p>No low-in-stock item. All's good.</p>")
    return "\n".join(lines)


def send_email(subject, sender, app_password, recipient, plain_text, html=None, cc=""):
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = recipient
    if cc:
        msg["Cc"] = cc
    msg.set_content(plain_text)
    if html:
        msg.add_alternative(html, subtype="html")

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
        server.starttls()
        server.login(sender, app_password)
        server.send_message(msg=msg)


def get_app_password(sender_email):
    import keyring  # imported lazily so --dry-run works without a keyring backend

    password = keyring.get_password(SERVICE, sender_email)
    if not password:
        raise RuntimeError(
            f"App password of {sender_email} not set; add it by running set_password.py."
        )
    return password


def write_preview(subject, html, out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(
        f"<!doctype html><html><head><meta charset='utf-8'><title>{escape(subject)}</title>"
        f"</head><body style='font-family:sans-serif'><h2>{escape(subject)}</h2>\n{html}\n"
        "</body></html>",
        encoding="utf-8",
    )


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Email an alert listing low-stock items.")
    p.add_argument("--file", type=Path, help="Workbook to read (overrides config.ini path)")
    p.add_argument(
        "--dry-run",
        action="store_true",
        help="Don't send email; print a summary and write output/report.html",
    )
    p.add_argument("--config", type=Path, help="Path to config.ini")
    return p.parse_args(argv)


def main(args):
    if args.file and args.dry_run and not (args.config or (app_dir() / "config.ini").exists()):
        # Zero-setup demo: no config file needed.
        s = {"sheet_name": DEFAULTS["sheet_name"], "header_row": int(DEFAULTS["header_row"]),
             "columns": default_columns(), "report_name": DEFAULTS["report_name"]}
    else:
        s = load_settings(args.config)

    today = date.today()
    stock_file_path = args.file or Path(s["folder_path"]) / s["file_name_pattern"].format(
        fy=fy_label(today)
    )

    stock_details, problems = read_stock(
        stock_file_path, s["sheet_name"], s["header_row"], s["columns"]
    )
    low_items = find_low_items(stock_details)
    subject = f"{s['report_name']} low stock – {today:%d %b %Y} ({len(low_items)} items)"
    html = build_html(low_items, problems)
    plain_text = build_plain_text(low_items, problems)

    if args.dry_run:
        out = app_dir() / "output" / "report.html"
        write_preview(subject, html, out)
        print(subject)
        print(plain_text.removeprefix("Your email app can't show HTML. "))
        print(f"\nHTML preview written to {out}")
        return

    send_email(
        subject=subject,
        sender=s["from"],
        app_password=get_app_password(s["from"]),
        recipient=s["send_to"],
        cc=s["cc"],
        plain_text=plain_text,
        html=html,
    )


def report_failure(args, details):
    """Log the traceback to error.txt and try to email it to the recipient."""
    log_path = app_dir() / "error.txt"
    with open(log_path, "a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M}\n{details}\n")
    if args.dry_run:
        print(details, file=sys.stderr)
        return
    try:
        s = load_settings(args.config)
        send_email(
            subject=f"[ERROR] {s['report_name']} stock tracker – {date.today():%d %b %Y}",
            sender=s["from"],
            app_password=get_app_password(s["from"]),
            recipient=s["send_to"],
            plain_text=details,
        )
    except Exception:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"error email could not be sent:\n{traceback.format_exc()}")


if __name__ == "__main__":
    cli_args = parse_args()
    try:
        main(cli_args)
    except Exception:
        report_failure(cli_args, traceback.format_exc())
        sys.exit(1)
