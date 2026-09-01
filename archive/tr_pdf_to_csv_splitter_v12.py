from __future__ import annotations

import csv
import re
from dataclasses import dataclass, asdict
from decimal import Decimal, InvalidOperation
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from pypdf import PdfReader


DATE_RE = r"\d{2}\s+[A-Z][a-z]{2}\s+\d{4}"
OPENING_BALANCE_RE = re.compile(
    r"Checking Account\s+€(?P<opening>\d+\.\d{2})\s+€(?P<money_in>\d{1,3}(?:,\d{3})*\.\d{2})\s+€(?P<money_out>\d{1,3}(?:,\d{3})*\.\d{2})\s+€(?P<ending>\d+\.\d{2})",
    re.DOTALL,
)
IBAN_RE = re.compile(r"\bIBAN\s+(?P<iban>[A-Z]{2}\d{2}[A-Z0-9]{10,30})\b")


ROW_RE = re.compile(
    rf"(?P<date>{DATE_RE})\s+"
    r"(?P<type>Transfer|Trade|Interest|Earnings|Fee|Card Transaction)\s+"
    r"(?P<description>.*?)\s+"
    r"€(?P<amount>\d{1,3}(?:,\d{3})*\.\d{2})\s+"
    r"€(?P<balance>\d{1,3}(?:,\d{3})*\.\d{2})"
    rf"(?=\s+(?:{DATE_RE})|\s*BALANCE OVERVIEW|\s*$)",
    re.DOTALL,
)


@dataclass
class TransactionRow:
    Date: str
    AccountIban: str
    Type: str
    Bucket: str
    Description: str
    Amount: str
    MoneyIn: str
    MoneyOut: str
    Balance: str
    CounterAccount: str
    Direction: str
    MainCategory: str
    SubCategory: str


@dataclass
class TradePositionRow:
    Isin: str
    Asset: str
    PositionQuantity: str
    LastTradeDate: str
    TradeCount: int


class PdfParseError(Exception):
    pass


def parse_euro(value: str) -> Decimal:
    normalized = value.replace(",", "").strip()
    try:
        return Decimal(normalized)
    except InvalidOperation as exc:
        raise PdfParseError(f"Kan bedrag niet parsen: {value!r}") from exc


def parse_decimal_flexible(value: str) -> Decimal:
    normalized = value.strip().replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation as exc:
        raise PdfParseError(f"Kan decimale waarde niet parsen: {value!r}") from exc


def format_decimal(value: Decimal) -> str:
    return f"{value:.2f}"


def format_quantity(value: Decimal) -> str:
    normalized = value.normalize()
    text = format(normalized, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text or "0"


def clean_text(text: str) -> str:
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_bucket(type_value: str) -> str:
    value = type_value.strip().lower()
    if value == "transfer":
        return "Transfer"
    if value == "trade":
        return "Trade"
    return "Other"


def classify(type_value: str, money_in: Decimal, money_out: Decimal) -> tuple[str, str, str]:
    direction = ""
    if money_in > Decimal("0.00"):
        direction = "Bij"
    elif money_out > Decimal("0.00"):
        direction = "Af"

    normalized_type = type_value.strip().lower()
    main_category = ""
    sub_category = ""

    if normalized_type == "interest":
        main_category = "Inkomsten"
        sub_category = "Rente"
    elif normalized_type == "earnings":
        main_category = "Inkomsten"
        sub_category = "Dividend"

    return direction, main_category, sub_category


def read_pdf_pages(pdf_path: Path) -> list[str]:
    reader = PdfReader(str(pdf_path))
    pages: list[str] = []
    for page in reader.pages:
        page_text = page.extract_text() or ""
        if page_text.strip():
            pages.append(page_text)
    if not pages:
        raise PdfParseError("Er kon geen tekst uit de pdf worden gelezen. Mogelijk is dit een scan/OCR-pdf.")
    return pages


def extract_opening_balance(all_text: str) -> Decimal:
    match = OPENING_BALANCE_RE.search(all_text)
    if not match:
        raise PdfParseError("Beginsaldo kon niet worden gevonden in de samenvatting van het pdf-bestand.")
    return parse_euro(match.group("opening"))


def extract_statement_end_date(all_text: str) -> str:
    match = re.search(r"\b\d{2}\s+[A-Z][a-z]{2}\s+\d{4}\s+-\s+(?P<end>\d{2}\s+[A-Z][a-z]{2}\s+\d{4})\b", all_text)
    if not match:
        raise PdfParseError("Einddatum van het overzicht kon niet worden gevonden in de pdf-header.")
    return to_yyyymmdd(match.group("end"))


def to_yyyymmdd(date_text: str) -> str:
    month_map = {
        "Jan": "01",
        "Feb": "02",
        "Mar": "03",
        "Apr": "04",
        "May": "05",
        "Jun": "06",
        "Jul": "07",
        "Aug": "08",
        "Sep": "09",
        "Oct": "10",
        "Nov": "11",
        "Dec": "12",
    }
    parts = clean_text(date_text).split(" ")
    if len(parts) != 3:
        raise PdfParseError(f"Onverwacht datumformaat: {date_text!r}")
    day, mon, year = parts
    if mon not in month_map:
        raise PdfParseError(f"Onbekende maandafkorting in datum: {date_text!r}")
    return f"{year}{month_map[mon]}{day}"


def extract_iban(all_text: str) -> str:
    match = IBAN_RE.search(all_text)
    if not match:
        raise PdfParseError("IBAN kon niet worden gevonden in de pdf-header.")
    return clean_text(match.group("iban"))


def extract_transactions_from_page(page_text: str) -> list[tuple[str, str, str, Decimal, Decimal]]:
    if "DATE TYPE DESCRIPTION MONEY IN MONEY" in page_text:
        page_text = page_text.split("DATE TYPE DESCRIPTION MONEY IN MONEY", 1)[1]

    if "BALANCE OVERVIEW" in page_text:
        page_text = page_text.split("BALANCE OVERVIEW", 1)[0]

    page_text = re.sub(
        r"TRADE REPUBLIC BANK GMBH, BRANCH NETHERLANDS.*?Page\s+\d+\s+from\s+\d+",
        " ",
        page_text,
        flags=re.DOTALL,
    )
    page_text = clean_text(page_text)

    rows: list[tuple[str, str, str, Decimal, Decimal]] = []
    for match in ROW_RE.finditer(page_text):
        date_value = clean_text(match.group("date"))
        type_value = clean_text(match.group("type"))
        description_value = clean_text(match.group("description"))
        amount_value = parse_euro(match.group("amount"))
        balance_value = parse_euro(match.group("balance"))
        rows.append((date_value, type_value, description_value, amount_value, balance_value))
    return rows


def parse_transactions(pdf_path: Path) -> tuple[str, str, Decimal, list[TransactionRow]]:
    pages = read_pdf_pages(pdf_path)
    all_text = "\n".join(pages)
    opening_balance = extract_opening_balance(all_text)
    iban = extract_iban(all_text)
    statement_end_date = extract_statement_end_date(all_text)

    parsed_rows: list[tuple[str, str, str, Decimal, Decimal]] = []
    for page_text in pages:
        parsed_rows.extend(extract_transactions_from_page(page_text))

    if not parsed_rows:
        raise PdfParseError("Er zijn geen transactieregels herkend in het pdf-bestand.")

    rows: list[TransactionRow] = []
    previous_balance = opening_balance
    for date_value, type_value, description_value, amount_value, balance_value in parsed_rows:
        delta = balance_value - previous_balance
        if delta >= Decimal("0.00"):
            money_in = delta
            money_out = Decimal("0.00")
        else:
            money_in = Decimal("0.00")
            money_out = -delta

        bucket = normalize_bucket(type_value)
        direction, main_category, sub_category = classify(type_value, money_in, money_out)

        rows.append(
            TransactionRow(
                Date=date_value,
                AccountIban=iban,
                Type=type_value,
                Bucket=bucket,
                Description=description_value,
                Amount=format_decimal(amount_value),
                MoneyIn=format_decimal(money_in),
                MoneyOut=format_decimal(money_out),
                Balance=format_decimal(balance_value),
                CounterAccount="",
                Direction=direction,
                MainCategory=main_category,
                SubCategory=sub_category,
            )
        )
        previous_balance = balance_value

    return iban, statement_end_date, opening_balance, rows


COMMON_FIELDS = [
    "Date",
    "AccountIban",
    "Type",
    "Bucket",
    "Description",
    "Amount",
    "MoneyIn",
    "MoneyOut",
    "Balance",
    "CounterAccount",
    "Direction",
    "MainCategory",
    "SubCategory",
]


def write_csv(file_path: Path, rows: list[TransactionRow]) -> None:
    with file_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=COMMON_FIELDS, delimiter=";")
        writer.writeheader()
        for row in rows:
            writer.writerow(asdict(row))


def write_other_csv(file_path: Path, rows: list[TransactionRow]) -> None:
    fields = [
        "Date",
        "AccountIban",
        "Type",
        "Description",
        "Amount",
        "MoneyIn",
        "MoneyOut",
        "Balance",
        "CounterAccount",
        "Direction",
        "MainCategory",
        "SubCategory",
    ]
    with file_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields, delimiter=";")
        writer.writeheader()
        for row in rows:
            data = asdict(row)
            data.pop("Bucket", None)
            writer.writerow(data)


def split_rows(rows: list[TransactionRow]) -> tuple[list[TransactionRow], list[TransactionRow], list[TransactionRow]]:
    transfers = [r for r in rows if r.Bucket == "Transfer"]
    trades = [r for r in rows if r.Bucket == "Trade"]
    other = [r for r in rows if r.Bucket == "Other"]
    return transfers, trades, other


def parse_trade_description(description: str) -> tuple[str, str, str, Decimal]:
    desc = clean_text(description)

    qty_match = re.search(r"(?i),\s*quantity:\s*(?P<qty>\d+(?:[.,]\d+)?)\b", desc)
    if not qty_match:
        raise PdfParseError(
            f"Trade-hoeveelheid kon niet uit de omschrijving worden gehaald: {description!r}"
        )

    quantity = parse_decimal_flexible(qty_match.group("qty"))
    prefix = clean_text(desc[:qty_match.start()].strip(" ,"))

    savings_match = re.match(
        r"(?i)^Savings\s+plan\s+execution\s+(?P<isin>[A-Z]{2}[A-Z0-9]{10})\s+(?P<asset>.+)$",
        prefix,
    )
    if savings_match:
        return (
            savings_match.group("isin"),
            clean_text(savings_match.group("asset")),
            "Buy",
            quantity,
        )

    trade_match = re.match(
        r"(?i)^(?P<action>Buy|Sell)\s+trade\s+(?P<isin>[A-Z]{2}[A-Z0-9]{10})\s+(?P<asset>.+)$",
        prefix,
    )
    if trade_match:
        return (
            trade_match.group("isin"),
            clean_text(trade_match.group("asset")),
            trade_match.group("action").title(),
            quantity,
        )

    raise PdfParseError(
        f"Trade-omschrijving heeft geen ondersteund patroon: {description!r}"
    )


def summarize_trade_positions(trades: list[TransactionRow]) -> tuple[list[TradePositionRow], list[str]]:
    positions: dict[tuple[str, str], Decimal] = {}
    last_trade_date: dict[tuple[str, str], str] = {}
    trade_count: dict[tuple[str, str], int] = {}
    warnings: list[str] = []

    for trade in trades:
        try:
            isin, asset, action, quantity = parse_trade_description(trade.Description)
        except Exception as exc:
            warnings.append(str(exc))
            continue

        if action == "Buy":
            signed_qty = quantity
        elif action == "Sell":
            signed_qty = -quantity
        else:
            warnings.append(
                f"Onbekende trade-actie voor trade: {trade.Date} | {trade.Description}"
            )
            continue

        key = (isin, asset)
        positions[key] = positions.get(key, Decimal("0")) + signed_qty
        last_trade_date[key] = trade.Date
        trade_count[key] = trade_count.get(key, 0) + 1

    summary_rows = [
        TradePositionRow(
            Isin=isin,
            Asset=asset,
            PositionQuantity=format_quantity(quantity),
            LastTradeDate=last_trade_date[(isin, asset)],
            TradeCount=trade_count[(isin, asset)],
        )
        for (isin, asset), quantity in sorted(positions.items(), key=lambda kv: ((kv[0][0] or ""), kv[0][1].lower()))
    ]
    return summary_rows, warnings


def write_trade_positions_csv(file_path: Path, rows: list[TradePositionRow]) -> None:
    fields = ["Isin", "Asset", "PositionQuantity", "LastTradeDate", "TradeCount"]
    with file_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fields, delimiter=";")
        writer.writeheader()
        for row in rows:
            writer.writerow(asdict(row))


def write_warnings_txt(file_path: Path, warnings: list[str]) -> None:
    with file_path.open("w", encoding="utf-8") as f:
        if warnings:
            for warning in warnings:
                f.write(warning + "\n")
        else:
            f.write("Geen waarschuwingen.\n")


def process_pdf(pdf_path: Path, output_dir: Path) -> tuple[str, str, Path, Path, Path, Path, Path, Path, int, int, int, int, int, int]:
    iban, statement_end_date, _, rows = parse_transactions(pdf_path)
    transfers, trades, other = split_rows(rows)
    position_rows, warnings = summarize_trade_positions(trades)

    output_dir.mkdir(parents=True, exist_ok=True)
    base_name = f"{statement_end_date}-TR-{iban}"
    transfers_file = output_dir / f"{base_name}-transfers.csv"
    trades_file = output_dir / f"{base_name}-trades.csv"
    other_file = output_dir / f"{base_name}-other.csv"
    all_file = output_dir / f"{base_name}-all-with-bucket.csv"
    positions_file = output_dir / f"{base_name}-trade-positions-summary.csv"
    warnings_file = output_dir / f"{base_name}-trade-positions-warnings.txt"

    write_csv(transfers_file, transfers)
    write_csv(trades_file, trades)
    write_other_csv(other_file, other)
    write_csv(all_file, rows)
    write_trade_positions_csv(positions_file, position_rows)
    write_warnings_txt(warnings_file, warnings)

    return (
        iban,
        statement_end_date,
        transfers_file,
        trades_file,
        other_file,
        all_file,
        positions_file,
        warnings_file,
        len(transfers),
        len(trades),
        len(other),
        len(rows),
        len(position_rows),
        len(warnings),
    )


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("PDF naar CSV's - Trade Republic")
        self.root.geometry("920x470")
        self.root.minsize(820, 380)

        self.pdf_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Kies een pdf-bestand en een doelmap.")

        self._build_ui()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="PDF-bestand").grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(frame, textvariable=self.pdf_var, width=96).grid(row=1, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text="Bladeren...", command=self.browse_pdf).grid(row=1, column=1, sticky="ew")

        ttk.Label(frame, text="Doelmap voor CSV-bestanden").grid(row=2, column=0, sticky="w", pady=(16, 6))
        ttk.Entry(frame, textvariable=self.output_var, width=96).grid(row=3, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text="Bladeren...", command=self.browse_output).grid(row=3, column=1, sticky="ew")

        ttk.Button(frame, text="Verwerken", command=self.run, width=20).grid(row=4, column=0, sticky="w", pady=(20, 8))

        ttk.Label(frame, text="Status").grid(row=5, column=0, sticky="w", pady=(16, 6))
        status = tk.Text(frame, height=12, wrap="word")
        status.grid(row=6, column=0, columnspan=2, sticky="nsew")
        status.insert("1.0", self.status_var.get())
        status.configure(state="disabled")
        self.status_text = status

        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(1, weight=0)
        frame.rowconfigure(6, weight=1)

    def set_status(self, text: str) -> None:
        self.status_var.set(text)
        self.status_text.configure(state="normal")
        self.status_text.delete("1.0", "end")
        self.status_text.insert("1.0", text)
        self.status_text.configure(state="disabled")

    def browse_pdf(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Kies pdf-bestand",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if file_path:
            self.pdf_var.set(file_path)
            if not self.output_var.get().strip():
                self.output_var.set(str(Path(file_path).parent))

    def browse_output(self) -> None:
        folder = filedialog.askdirectory(title="Kies doelmap voor csv-bestanden")
        if folder:
            self.output_var.set(folder)

    def run(self) -> None:
        pdf_path_raw = self.pdf_var.get().strip()
        output_dir_raw = self.output_var.get().strip()

        if not pdf_path_raw:
            messagebox.showwarning("Ontbrekend pdf-bestand", "Kies eerst een pdf-bestand.")
            return
        if not output_dir_raw:
            messagebox.showwarning("Ontbrekende doelmap", "Kies eerst een doelmap.")
            return

        pdf_path = Path(pdf_path_raw)
        output_dir = Path(output_dir_raw)

        if not pdf_path.exists():
            messagebox.showerror("Bestand niet gevonden", f"Pdf-bestand bestaat niet:\n{pdf_path}")
            return

        try:
            (
                iban,
                statement_end_date,
                transfers_file,
                trades_file,
                other_file,
                all_file,
                positions_file,
                warnings_file,
                transfers_count,
                trades_count,
                other_count,
                total_count,
                positions_count,
                warnings_count,
            ) = process_pdf(pdf_path, output_dir)
        except Exception as exc:
            messagebox.showerror("Verwerken mislukt", str(exc))
            self.set_status(f"Fout:\n{exc}")
            return

        status_text = (
            "Verwerken gereed.\n\n"
            f"Datum in bestandsnaam: {statement_end_date}\n"
            f"IBAN: {iban}\n"
            f"Transfers: {transfers_count}\n"
            f"Trades: {trades_count}\n"
            f"Overig: {other_count}\n"
            f"Totaal: {total_count}\n"
            f"Trade-posities samengevat: {positions_count}\n"
            f"Trade-waarschuwingen: {warnings_count}\n\n"
            f"Bestanden:\n{transfers_file}\n{trades_file}\n{other_file}\n{all_file}\n{positions_file}\n{warnings_file}"
        )
        self.set_status(status_text)
        messagebox.showinfo("Klaar", status_text)


def main() -> None:
    root = tk.Tk()
    app = App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
