from __future__ import annotations

import argparse
import calendar
import csv
import hashlib
import re
import unicodedata
from dataclasses import dataclass, asdict
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pdfplumber
from pypdf import PdfReader


# ============================================================
# Algemene output
# ============================================================

CSV_SEPARATOR = ";"
CSV_ENCODING = "utf-8-sig"


@dataclass
class ProcessResult:
    source: str
    account: str
    statement_end_date: str
    files: list[Path]
    counts: dict[str, int]
    warnings: list[str]


class StatementParseError(Exception):
    pass


def write_dict_rows_csv(file_path: Path, fields: list[str], rows: list[dict[str, object]]) -> None:
    file_path.parent.mkdir(parents=True, exist_ok=True)
    with file_path.open("w", newline="", encoding=CSV_ENCODING) as f:
        writer = csv.DictWriter(f, fieldnames=fields, delimiter=CSV_SEPARATOR, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({field: row.get(field, "") for field in fields})


def write_text_file(file_path: Path, lines: list[str]) -> None:
    file_path.parent.mkdir(parents=True, exist_ok=True)
    with file_path.open("w", encoding="utf-8") as f:
        if lines:
            for line in lines:
                f.write(line + "\n")
        else:
            f.write("Geen waarschuwingen.\n")


def result_to_text(result: ProcessResult) -> str:
    counts = "\n".join(f"{key}: {value}" for key, value in result.counts.items())
    files = "\n".join(str(path) for path in result.files)
    warning_text = ""
    if result.warnings:
        warning_text = "\n\nWaarschuwingen:\n" + "\n".join(result.warnings[:20])
        if len(result.warnings) > 20:
            warning_text += f"\n... plus {len(result.warnings) - 20} extra waarschuwingen"

    return (
        "Verwerken gereed.\n\n"
        f"Bron: {result.source}\n"
        f"Datum in bestandsnaam: {result.statement_end_date}\n"
        f"Account: {result.account}\n\n"
        f"Aantallen:\n{counts}\n\n"
        f"Bestanden:\n{files}"
        f"{warning_text}"
    )


# ============================================================
# Trade Republic parser/splitter
# Gebaseerd op de bestaande TR-splitter, maar met nieuwe namen:
# - raw-transactions.csv
# - portfolio-import.csv
# - cli-import.csv
# ============================================================

TR_DATE_RE = r"\d{2}\s+[A-Z][a-z]{2}\s+\d{4}"
TR_OPENING_BALANCE_RE = re.compile(
    r"Checking Account\s+€(?P<opening>\d+\.\d{2})\s+€(?P<money_in>\d{1,3}(?:,\d{3})*\.\d{2})\s+€(?P<money_out>\d{1,3}(?:,\d{3})*\.\d{2})\s+€(?P<ending>\d+\.\d{2})",
    re.DOTALL,
)
TR_IBAN_RE = re.compile(r"\bIBAN\s+(?P<iban>[A-Z]{2}\d{2}[A-Z0-9]{10,30})\b")

TR_ROW_RE = re.compile(
    rf"(?P<date>{TR_DATE_RE})\s+"
    r"(?P<type>Transfer|Trade|Interest|Earnings|Fee|Card Transaction)\s+"
    r"(?P<description>.*?)\s+"
    r"€(?P<amount>\d{1,3}(?:,\d{3})*\.\d{2})\s+"
    r"€(?P<balance>\d{1,3}(?:,\d{3})*\.\d{2})"
    rf"(?=\s+(?:{TR_DATE_RE})|\s*BALANCE OVERVIEW|\s*$)",
    re.DOTALL,
)


@dataclass
class TrTransactionRow:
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
class TrTradePositionRow:
    Isin: str
    Asset: str
    PositionQuantity: str
    LastTradeDate: str
    TradeCount: int


TR_COMMON_FIELDS = [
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

TR_CLI_FIELDS = [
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

TR_POSITION_FIELDS = ["Isin", "Asset", "PositionQuantity", "LastTradeDate", "TradeCount"]


def tr_parse_euro(value: str) -> Decimal:
    normalized = value.replace(",", "").strip()
    try:
        return Decimal(normalized)
    except InvalidOperation as exc:
        raise StatementParseError(f"Kan TR-bedrag niet parsen: {value!r}") from exc


def tr_parse_decimal_flexible(value: str) -> Decimal:
    normalized = value.strip().replace(",", ".")
    try:
        return Decimal(normalized)
    except InvalidOperation as exc:
        raise StatementParseError(f"Kan TR-decimale waarde niet parsen: {value!r}") from exc


def tr_format_money(value: Decimal) -> str:
    return f"{value:.2f}"


def tr_format_quantity(value: Decimal) -> str:
    normalized = value.normalize()
    text = format(normalized, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return text or "0"


def tr_clean_text(text: str) -> str:
    text = text.replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def tr_normalize_bucket(type_value: str) -> str:
    value = type_value.strip().lower()
    if value == "transfer":
        return "Transfer"
    if value == "trade":
        return "Trade"
    return "Other"


def tr_classify(type_value: str, money_in: Decimal, money_out: Decimal) -> tuple[str, str, str]:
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


def tr_read_pdf_pages(pdf_path: Path) -> list[str]:
    reader = PdfReader(str(pdf_path))
    pages: list[str] = []
    for page in reader.pages:
        page_text = page.extract_text() or ""
        if page_text.strip():
            pages.append(page_text)
    if not pages:
        raise StatementParseError("Er kon geen tekst uit de TR-pdf worden gelezen. Mogelijk is dit een scan/OCR-pdf.")
    return pages


def tr_extract_opening_balance(all_text: str) -> Decimal:
    match = TR_OPENING_BALANCE_RE.search(all_text)
    if not match:
        raise StatementParseError("TR-beginsaldo kon niet worden gevonden in de samenvatting van het pdf-bestand.")
    return tr_parse_euro(match.group("opening"))


def tr_to_yyyymmdd(date_text: str) -> str:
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
    parts = tr_clean_text(date_text).split(" ")
    if len(parts) != 3:
        raise StatementParseError(f"Onverwacht TR-datumformaat: {date_text!r}")
    day, mon, year = parts
    if mon not in month_map:
        raise StatementParseError(f"Onbekende maandafkorting in TR-datum: {date_text!r}")
    return f"{year}{month_map[mon]}{day}"


def tr_extract_statement_end_date(all_text: str) -> str:
    match = re.search(r"\b\d{2}\s+[A-Z][a-z]{2}\s+\d{4}\s+-\s+(?P<end>\d{2}\s+[A-Z][a-z]{2}\s+\d{4})\b", all_text)
    if not match:
        raise StatementParseError("TR-einddatum van het overzicht kon niet worden gevonden in de pdf-header.")
    return tr_to_yyyymmdd(match.group("end"))


def tr_extract_iban(all_text: str) -> str:
    match = TR_IBAN_RE.search(all_text)
    if not match:
        raise StatementParseError("TR-IBAN kon niet worden gevonden in de pdf-header.")
    return tr_clean_text(match.group("iban"))


def tr_extract_transactions_from_page(page_text: str) -> list[tuple[str, str, str, Decimal, Decimal]]:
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
    page_text = tr_clean_text(page_text)

    rows: list[tuple[str, str, str, Decimal, Decimal]] = []
    for match in TR_ROW_RE.finditer(page_text):
        date_value = tr_clean_text(match.group("date"))
        type_value = tr_clean_text(match.group("type"))
        description_value = tr_clean_text(match.group("description"))
        amount_value = tr_parse_euro(match.group("amount"))
        balance_value = tr_parse_euro(match.group("balance"))
        rows.append((date_value, type_value, description_value, amount_value, balance_value))
    return rows


def tr_parse_transactions(pdf_path: Path) -> tuple[str, str, Decimal, list[TrTransactionRow]]:
    pages = tr_read_pdf_pages(pdf_path)
    all_text = "\n".join(pages)
    opening_balance = tr_extract_opening_balance(all_text)
    iban = tr_extract_iban(all_text)
    statement_end_date = tr_extract_statement_end_date(all_text)

    parsed_rows: list[tuple[str, str, str, Decimal, Decimal]] = []
    for page_text in pages:
        parsed_rows.extend(tr_extract_transactions_from_page(page_text))

    if not parsed_rows:
        raise StatementParseError("Er zijn geen TR-transactieregels herkend in het pdf-bestand.")

    rows: list[TrTransactionRow] = []
    previous_balance = opening_balance
    for date_value, type_value, description_value, amount_value, balance_value in parsed_rows:
        delta = balance_value - previous_balance
        if delta >= Decimal("0.00"):
            money_in = delta
            money_out = Decimal("0.00")
        else:
            money_in = Decimal("0.00")
            money_out = -delta

        bucket = tr_normalize_bucket(type_value)
        direction, main_category, sub_category = tr_classify(type_value, money_in, money_out)

        rows.append(
            TrTransactionRow(
                Date=date_value,
                AccountIban=iban,
                Type=type_value,
                Bucket=bucket,
                Description=description_value,
                Amount=tr_format_money(amount_value),
                MoneyIn=tr_format_money(money_in),
                MoneyOut=tr_format_money(money_out),
                Balance=tr_format_money(balance_value),
                CounterAccount="",
                Direction=direction,
                MainCategory=main_category,
                SubCategory=sub_category,
            )
        )
        previous_balance = balance_value

    return iban, statement_end_date, opening_balance, rows


def tr_write_full_csv(file_path: Path, rows: list[TrTransactionRow]) -> None:
    dict_rows = [asdict(row) for row in rows]
    write_dict_rows_csv(file_path, TR_COMMON_FIELDS, dict_rows)


def tr_write_cli_csv(file_path: Path, rows: list[TrTransactionRow]) -> None:
    dict_rows = []
    for row in rows:
        data = asdict(row)
        data.pop("Bucket", None)
        dict_rows.append(data)
    write_dict_rows_csv(file_path, TR_CLI_FIELDS, dict_rows)


def tr_split_rows(rows: list[TrTransactionRow]) -> tuple[list[TrTransactionRow], list[TrTransactionRow], list[TrTransactionRow]]:
    transfers = [row for row in rows if row.Bucket == "Transfer"]
    trades = [row for row in rows if row.Bucket == "Trade"]
    other = [row for row in rows if row.Bucket == "Other"]
    return transfers, trades, other


def tr_parse_trade_description(description: str) -> tuple[str, str, str, Decimal]:
    desc = tr_clean_text(description)

    qty_match = re.search(r"(?i),\s*quantity:\s*(?P<qty>\d+(?:[.,]\d+)?)\b", desc)
    if not qty_match:
        raise StatementParseError(
            f"TR trade-hoeveelheid kon niet uit de omschrijving worden gehaald: {description!r}"
        )

    quantity = tr_parse_decimal_flexible(qty_match.group("qty"))
    prefix = tr_clean_text(desc[: qty_match.start()].strip(" ,"))

    savings_match = re.match(
        r"(?i)^Savings\s+plan\s+execution\s+(?P<isin>[A-Z]{2}[A-Z0-9]{10})\s+(?P<asset>.+)$",
        prefix,
    )
    if savings_match:
        return (
            savings_match.group("isin"),
            tr_clean_text(savings_match.group("asset")),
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
            tr_clean_text(trade_match.group("asset")),
            trade_match.group("action").title(),
            quantity,
        )

    raise StatementParseError(f"TR trade-omschrijving heeft geen ondersteund patroon: {description!r}")


def tr_summarize_trade_positions(trades: list[TrTransactionRow]) -> tuple[list[TrTradePositionRow], list[str]]:
    positions: dict[tuple[str, str], Decimal] = {}
    last_trade_date: dict[tuple[str, str], str] = {}
    trade_count: dict[tuple[str, str], int] = {}
    warnings: list[str] = []

    for trade in trades:
        try:
            isin, asset, action, quantity = tr_parse_trade_description(trade.Description)
        except Exception as exc:
            warnings.append(str(exc))
            continue

        if action == "Buy":
            signed_qty = quantity
        elif action == "Sell":
            signed_qty = -quantity
        else:
            warnings.append(f"Onbekende TR trade-actie: {trade.Date} | {trade.Description}")
            continue

        key = (isin, asset)
        positions[key] = positions.get(key, Decimal("0")) + signed_qty
        last_trade_date[key] = trade.Date
        trade_count[key] = trade_count.get(key, 0) + 1

    summary_rows = [
        TrTradePositionRow(
            Isin=isin,
            Asset=asset,
            PositionQuantity=tr_format_quantity(quantity),
            LastTradeDate=last_trade_date[(isin, asset)],
            TradeCount=trade_count[(isin, asset)],
        )
        for (isin, asset), quantity in sorted(positions.items(), key=lambda kv: ((kv[0][0] or ""), kv[0][1].lower()))
    ]
    return summary_rows, warnings


def tr_write_trade_positions_csv(file_path: Path, rows: list[TrTradePositionRow]) -> None:
    dict_rows = [asdict(row) for row in rows]
    write_dict_rows_csv(file_path, TR_POSITION_FIELDS, dict_rows)


def process_trade_republic_pdf(pdf_path: Path, output_dir: Path) -> ProcessResult:
    iban, statement_end_date, _, rows = tr_parse_transactions(pdf_path)
    transfers, trades, other = tr_split_rows(rows)
    position_rows, warnings = tr_summarize_trade_positions(trades)

    output_dir.mkdir(parents=True, exist_ok=True)
    base_name = f"{statement_end_date}-TR-{iban}"

    raw_file = output_dir / f"{base_name}-raw-transactions.csv"
    portfolio_file = output_dir / f"{base_name}-portfolio-import.csv"
    cli_file = output_dir / f"{base_name}-cli-import.csv"
    positions_file = output_dir / f"{base_name}-trade-positions-summary.csv"
    warnings_file = output_dir / f"{base_name}-trade-positions-warnings.txt"

    # Voor TR is de huidige portfolio-import hetzelfde all-with-bucket bestand als voorheen.
    # raw-transactions is bewust ook volledig, zodat je audit-bestand en importbestand apart hebt.
    tr_write_full_csv(raw_file, rows)
    tr_write_full_csv(portfolio_file, rows)
    tr_write_cli_csv(cli_file, other)
    tr_write_trade_positions_csv(positions_file, position_rows)
    write_text_file(warnings_file, warnings)

    return ProcessResult(
        source="Trade Republic",
        account=iban,
        statement_end_date=statement_end_date,
        files=[raw_file, portfolio_file, cli_file, positions_file, warnings_file],
        counts={
            "transfers": len(transfers),
            "trades": len(trades),
            "cli_import_rows": len(other),
            "raw_rows": len(rows),
            "position_rows": len(position_rows),
            "warnings": len(warnings),
        },
        warnings=warnings,
    )


# ============================================================
# GoldRepublic parser/splitter
# ============================================================

GR_SOURCE_SYSTEM = "GoldRepublic"
GR_SOURCE_PREFIX = "GR"
GR_BULLION_VALUES = ("Silver", "Gold", "Platinum")
GR_METAL_CODES = {
    "Gold": "XAU",
    "Silver": "XAG",
    "Platinum": "XPT",
}

GR_TRANSACTION_START_RE = re.compile(
    r"^(?P<transaction_type>[A-Za-z][A-Za-z /&\-]*?)\s+"
    r"(?P<date>\d{2}-\d{2}-\d{4})\s+"
    r"(?P<rest>.+)$"
)
GR_MONEY_RE = re.compile(r"€\s*-?\s*\d[\d.,]*")
GR_ORDER_RE = re.compile(r"Processing order\s+(\d+)", re.IGNORECASE)
GR_PDF_PERIOD_END_RE = re.compile(r"(\d{4})-(\d{2})-(\d{2})")
GR_ACCOUNT_NUMBER_RE = re.compile(r"Account Number\s+(\S+)", re.IGNORECASE)

GR_DETAIL_KEYS = [
    "Product",
    "Date Submitted",
    "Execution Date",
    "Action",
    "Transaction Value",
    "Fee",
    "Handling Costs",
    "Volume",
    "Total",
]

GR_RAW_COLUMNS = [
    "page",
    "transaction_type",
    "date",
    "description",
    "bullion",
    "amount_eur",
    "balance_eur",
    "product",
    "date_submitted",
    "execution_date",
    "action",
    "transaction_value",
    "fee",
    "handling_costs",
    "volume",
    "total",
    "source_system",
    "source_event_key",
    "validation_warnings",
]

GR_TR_COMPAT_COLUMNS = [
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

GR_PORTFOLIO_EXTRA_COLUMNS = [
    "SourceSystem",
    "SourceEventKey",
    "AssetCode",
    "AssetName",
    "AssetCurrency",
    "QuantityUnit",
    "Action",
    "Quantity",
    "Price",
    "TransactionValue",
    "Fee",
    "HandlingCosts",
    "Total",
    "NetAmount",
    "Product",
    "DateSubmitted",
    "ExecutionDate",
    "ValidationWarnings",
]

GR_PORTFOLIO_COLUMNS = GR_TR_COMPAT_COLUMNS + GR_PORTFOLIO_EXTRA_COLUMNS

GR_CLI_COLUMNS = [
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

GR_RAW_MONEY_COLUMNS = {
    "amount_eur",
    "balance_eur",
    "transaction_value",
    "fee",
    "handling_costs",
    "total",
}
GR_RAW_DECIMAL_COLUMNS = {"volume"}

GR_IMPORT_MONEY_COLUMNS = {
    "Amount",
    "MoneyIn",
    "MoneyOut",
    "Balance",
    "TransactionValue",
    "Fee",
    "HandlingCosts",
    "Total",
    "NetAmount",
}
GR_IMPORT_DECIMAL_COLUMNS = {"Quantity", "Price"}


def gr_clean_text(value: str | None) -> str:
    if value is None:
        return ""
    value = (
        value.replace("\xa0", " ")
        .replace("Â", "")
        .replace("−", "-")
        .replace("–", "-")
    )
    return re.sub(r"\s+", " ", value).strip()


def gr_normalize_decimal_number(value: str) -> str:
    text = gr_clean_text(value)
    text = text.replace("€", "").replace(" ", "")
    text = text.replace("−", "-").replace("–", "-")

    if not text:
        return ""

    last_dot = text.rfind(".")
    last_comma = text.rfind(",")

    if last_dot >= 0 and last_comma >= 0:
        if last_dot > last_comma:
            text = text.replace(",", "")
        else:
            text = text.replace(".", "").replace(",", ".")
    elif last_comma >= 0:
        text = text.replace(".", "").replace(",", ".")

    return text


def gr_parse_decimal(value: str | Decimal | int | float | None) -> Decimal | None:
    if value is None:
        return None
    if isinstance(value, Decimal):
        return value

    text = gr_normalize_decimal_number(str(value))
    if not text:
        return None

    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def gr_zero_if_none(value: Decimal | None) -> Decimal:
    return value if value is not None else Decimal("0")


def gr_abs_decimal(value: Decimal | None) -> Decimal:
    return abs(gr_zero_if_none(value))


def gr_decimal_to_csv(value: Decimal | None, places: int | None = None) -> str:
    if value is None:
        return ""
    if places is not None:
        quantum = Decimal("1").scaleb(-places)
        value = value.quantize(quantum, rounding=ROUND_HALF_UP)
    return format(value, "f")


def gr_money_to_csv(value: Decimal | None) -> str:
    return gr_decimal_to_csv(value, places=2)


def gr_decimal_value_to_csv(value: Decimal | None) -> str:
    if value is None:
        return ""
    return format(value, "f")


def gr_parse_source_date(value: str) -> datetime:
    return datetime.strptime(value, "%d-%m-%Y")


def gr_import_date(value: str) -> str:
    return gr_parse_source_date(value).strftime("%d %b %Y")


def gr_is_transaction_header(line: str) -> bool:
    return line.startswith("Transaction Type Date Description")


def gr_is_footer_or_noise(line: str) -> bool:
    return (
        line.startswith("GOLDREPUBLIC BV |")
        or line.startswith("BANK NL")
        or line.startswith("T: +")
        or line.startswith("INFO@")
        or line.startswith("WWW.")
    )


def gr_split_description_and_bullion(text_before_amounts: str) -> tuple[str, str]:
    text_before_amounts = gr_clean_text(text_before_amounts)
    m = re.match(
        rf"^(?P<description>.*?)(?:\s+(?P<bullion>{'|'.join(GR_BULLION_VALUES)}|-))$",
        text_before_amounts,
    )
    if not m:
        return text_before_amounts, ""

    description = gr_clean_text(m.group("description"))
    bullion = m.group("bullion") or ""
    if bullion == "-":
        bullion = ""

    return description, bullion


def gr_parse_main_line(line: str) -> dict[str, object] | None:
    line = gr_clean_text(line)
    m = GR_TRANSACTION_START_RE.match(line)
    if not m:
        return None

    transaction_type = m.group("transaction_type")
    date = m.group("date")
    rest = m.group("rest")

    money_matches = list(GR_MONEY_RE.finditer(rest))
    if len(money_matches) < 2:
        return None

    amount_match = money_matches[-2]
    balance_match = money_matches[-1]

    text_before_amounts = rest[: amount_match.start()].strip()
    amount_text = amount_match.group(0)
    balance_text = balance_match.group(0)

    description, bullion = gr_split_description_and_bullion(text_before_amounts)

    return {
        "transaction_type": transaction_type,
        "date": date,
        "description": description,
        "bullion": bullion,
        "amount_eur": gr_parse_decimal(amount_text),
        "balance_eur": gr_parse_decimal(balance_text),
    }


def gr_is_transaction_start(line: str) -> bool:
    return gr_parse_main_line(line) is not None


def gr_detail_column_name(key: str) -> str:
    return key.lower().replace(" ", "_")


def gr_parse_detail_line(line: str) -> tuple[str, str] | None:
    line = gr_clean_text(line)
    for key in sorted(GR_DETAIL_KEYS, key=len, reverse=True):
        if line == key:
            return gr_detail_column_name(key), ""
        if line.startswith(key + " "):
            return gr_detail_column_name(key), gr_clean_text(line[len(key) :])
    return None


def gr_normalize_detail_value(column: str, value: str) -> object:
    if column in {"transaction_value", "fee", "handling_costs", "total", "volume"}:
        return gr_parse_decimal(value)
    return value


def gr_extract_pdf_text(pdf_path: str | Path) -> str:
    parts: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            parts.append(page.extract_text() or "")
    return "\n".join(parts)


def gr_extract_account_number(pdf_path: str | Path) -> str:
    text = gr_extract_pdf_text(pdf_path)
    match = GR_ACCOUNT_NUMBER_RE.search(text)
    if match:
        return gr_clean_text(match.group(1))
    return "unknown"


def gr_collect_transaction_lines(pdf_path: str | Path) -> list[tuple[int, str]]:
    section_lines: list[tuple[int, str]] = []
    in_transactions = False
    done = False

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            raw_text = page.extract_text() or ""
            lines = [gr_clean_text(line) for line in raw_text.splitlines()]
            lines = [line for line in lines if line]

            start_index = 0
            if not in_transactions:
                start_index = next((i for i, line in enumerate(lines) if line == "Transactions"), -1)
                if start_index < 0:
                    continue
                start_index += 1
                in_transactions = True

            for line in lines[start_index:]:
                if line.startswith("Closing balance"):
                    done = True
                    in_transactions = False
                    break

                if line == "Transactions" or gr_is_transaction_header(line) or gr_is_footer_or_noise(line):
                    continue

                section_lines.append((page_num, line))

            if done:
                break

    return section_lines


def gr_slugify(value: str) -> str:
    value = gr_clean_text(value).upper()
    value = re.sub(r"[^A-Z0-9]+", "-", value).strip("-")
    return value or "TX"


def gr_make_source_event_key(row: dict[str, object], account_key: str) -> str:
    description = str(row.get("description") or "")
    order_match = GR_ORDER_RE.search(description)
    if order_match:
        return f"{GR_SOURCE_PREFIX}:{account_key}:ORDER:{order_match.group(1)}"

    fingerprint = "|".join(
        [
            account_key,
            str(row.get("transaction_type") or ""),
            str(row.get("date") or ""),
            str(row.get("description") or ""),
            gr_decimal_to_csv(row.get("amount_eur") if isinstance(row.get("amount_eur"), Decimal) else None),
            gr_decimal_to_csv(row.get("balance_eur") if isinstance(row.get("balance_eur"), Decimal) else None),
        ]
    )
    digest = hashlib.sha1(fingerprint.encode("utf-8")).hexdigest()[:12]
    transaction_type = gr_slugify(str(row.get("transaction_type") or "TX"))
    return f"{GR_SOURCE_PREFIX}:{account_key}:{transaction_type}:{digest}"


def gr_money_equal(left: Decimal, right: Decimal) -> bool:
    return abs(left - right) <= Decimal("0.01")


def gr_validate_row(row: dict[str, object]) -> list[str]:
    warnings: list[str] = []
    transaction_type = str(row.get("transaction_type") or "")
    action = str(row.get("action") or "").strip().lower()
    amount = row.get("amount_eur") if isinstance(row.get("amount_eur"), Decimal) else None
    transaction_value = row.get("transaction_value") if isinstance(row.get("transaction_value"), Decimal) else None
    fee = row.get("fee") if isinstance(row.get("fee"), Decimal) else None
    handling = row.get("handling_costs") if isinstance(row.get("handling_costs"), Decimal) else None
    total = row.get("total") if isinstance(row.get("total"), Decimal) else None

    if transaction_type in {"Savings Order", "Market Order"}:
        if action not in {"buy", "sell"}:
            warnings.append("Trade heeft geen Action Buy/Sell")
            return warnings

        if transaction_value is None:
            warnings.append("Trade mist Transaction Value")
        if total is None:
            warnings.append("Trade mist Total")
        if amount is None:
            warnings.append("Trade mist Amount")

        if transaction_value is not None and total is not None:
            costs = gr_zero_if_none(fee) + gr_zero_if_none(handling)
            expected_total = transaction_value + costs if action == "buy" else transaction_value - costs
            if not gr_money_equal(expected_total, total):
                warnings.append(
                    f"Total mismatch: verwacht {gr_money_to_csv(expected_total)}, gevonden {gr_money_to_csv(total)}"
                )

        if amount is not None and total is not None:
            expected_amount = -total if action == "buy" else total
            if not gr_money_equal(expected_amount, amount):
                warnings.append(
                    f"Amount mismatch: verwacht {gr_money_to_csv(expected_amount)}, gevonden {gr_money_to_csv(amount)}"
                )

    elif transaction_type == "Cost Order":
        if amount is not None and amount >= 0:
            warnings.append("Cost Order verwacht negatief Amount")

    elif transaction_type in {"Direct Debit", "Deposit"}:
        if amount is not None and amount <= 0:
            warnings.append(f"{transaction_type} verwacht positief Amount")

    elif transaction_type == "Withdrawal":
        if amount is not None and amount >= 0:
            warnings.append("Withdrawal verwacht negatief Amount")

    return warnings


def gr_parse_pdf(pdf_path: str | Path, account_key: str) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    lines = gr_collect_transaction_lines(pdf_path)

    i = 0
    while i < len(lines):
        page_num, line = lines[i]
        row = gr_parse_main_line(line)
        if row is None:
            i += 1
            continue

        row["page"] = page_num
        for key in GR_DETAIL_KEYS:
            row.setdefault(gr_detail_column_name(key), "")

        i += 1
        while i < len(lines) and not gr_is_transaction_start(lines[i][1]):
            detail = gr_parse_detail_line(lines[i][1])
            if detail:
                column, value = detail
                row[column] = gr_normalize_detail_value(column, value)
            i += 1

        row["source_system"] = GR_SOURCE_SYSTEM
        row["source_event_key"] = gr_make_source_event_key(row, account_key)
        row["validation_warnings"] = " | ".join(gr_validate_row(row))
        rows.append(row)

    return rows


def gr_build_prefix(pdf_path: str | Path, account_key: str, rows: list[dict[str, object]]) -> str:
    path = Path(pdf_path)
    dates = GR_PDF_PERIOD_END_RE.findall(path.name)
    if dates:
        y, m, d = dates[-1]
        end_date = f"{y}{m}{d}"
    elif rows:
        max_date = max(gr_parse_source_date(str(row["date"])) for row in rows if row.get("date"))
        end_date = max_date.strftime("%Y%m%d")
    else:
        end_date = datetime.now().strftime("%Y%m%d")

    safe_account = re.sub(r"[^A-Za-z0-9]+", "", account_key) or "unknown"
    return f"{end_date}-{GR_SOURCE_PREFIX}-{safe_account}"


def gr_product_location(product: str) -> str:
    if "," not in product:
        return ""
    return gr_clean_text(product.split(",", 1)[1])


def gr_location_code(product: str) -> str:
    location = gr_product_location(product)
    if not location:
        return ""
    normalized = unicodedata.normalize("NFKD", location)
    ascii_text = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return gr_slugify(ascii_text)


def gr_asset_code(row: dict[str, object]) -> str:
    bullion = str(row.get("bullion") or "")
    if not bullion:
        return ""
    metal_code = GR_METAL_CODES.get(bullion, gr_slugify(bullion))
    loc_code = gr_location_code(str(row.get("product") or ""))
    return f"GR:{metal_code}:{loc_code}" if loc_code else f"GR:{metal_code}"


def gr_portfolio_description(row: dict[str, object]) -> str:
    parts = [str(row.get("description") or "")]
    product = str(row.get("product") or "")
    action = str(row.get("action") or "")
    date_submitted = str(row.get("date_submitted") or "")
    execution_date = str(row.get("execution_date") or "")

    if product:
        parts.append(product)
    if action:
        parts.append(action)
    if date_submitted:
        parts.append(f"submitted {date_submitted}")
    if execution_date:
        parts.append(f"executed {execution_date}")

    return " | ".join(part for part in parts if part)


def gr_direction_from_amount(amount: Decimal | None) -> str:
    if amount is None or amount == 0:
        return ""
    return "Bij" if amount > 0 else "Af"


def gr_money_in(amount: Decimal | None) -> Decimal:
    if amount is None or amount <= 0:
        return Decimal("0")
    return amount


def gr_money_out(amount: Decimal | None) -> Decimal:
    if amount is None or amount >= 0:
        return Decimal("0")
    return abs(amount)


def gr_type_and_bucket(row: dict[str, object]) -> tuple[str, str]:
    transaction_type = str(row.get("transaction_type") or "")
    if transaction_type in {"Direct Debit", "Deposit", "Withdrawal"}:
        return "Transfer", "Transfer"
    if transaction_type in {"Savings Order", "Market Order"}:
        return "Trade", "Trade"
    if transaction_type == "Cost Order":
        return "Cost", "Other"
    return transaction_type or "Other", "Other"


def gr_price_per_unit(row: dict[str, object]) -> Decimal | None:
    transaction_value = row.get("transaction_value") if isinstance(row.get("transaction_value"), Decimal) else None
    volume = row.get("volume") if isinstance(row.get("volume"), Decimal) else None
    if transaction_value is None or volume is None or volume == 0:
        return None
    return (transaction_value / volume).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def gr_build_portfolio_rows(raw_rows: list[dict[str, object]], account_key: str) -> list[dict[str, object]]:
    portfolio_rows: list[dict[str, object]] = []

    for row in raw_rows:
        amount = row.get("amount_eur") if isinstance(row.get("amount_eur"), Decimal) else None
        balance = row.get("balance_eur") if isinstance(row.get("balance_eur"), Decimal) else None
        event_type, bucket = gr_type_and_bucket(row)

        portfolio_rows.append(
            {
                "Date": gr_import_date(str(row["date"])),
                "AccountIban": account_key,
                "Type": event_type,
                "Bucket": bucket,
                "Description": gr_portfolio_description(row),
                "Amount": gr_abs_decimal(amount),
                "MoneyIn": gr_money_in(amount),
                "MoneyOut": gr_money_out(amount),
                "Balance": balance,
                "CounterAccount": "",
                "Direction": gr_direction_from_amount(amount),
                "MainCategory": "",
                "SubCategory": "",
                "SourceSystem": GR_SOURCE_SYSTEM,
                "SourceEventKey": row.get("source_event_key") or "",
                "AssetCode": gr_asset_code(row),
                "AssetName": row.get("product") or row.get("bullion") or "",
                "AssetCurrency": "EUR" if row.get("bullion") else "",
                "QuantityUnit": "gram" if row.get("bullion") else "",
                "Action": row.get("action") or "",
                "Quantity": row.get("volume") if isinstance(row.get("volume"), Decimal) else None,
                "Price": gr_price_per_unit(row),
                "TransactionValue": row.get("transaction_value") if isinstance(row.get("transaction_value"), Decimal) else None,
                "Fee": row.get("fee") if isinstance(row.get("fee"), Decimal) else None,
                "HandlingCosts": row.get("handling_costs") if isinstance(row.get("handling_costs"), Decimal) else None,
                "Total": row.get("total") if isinstance(row.get("total"), Decimal) else None,
                "NetAmount": amount,
                "Product": row.get("product") or "",
                "DateSubmitted": row.get("date_submitted") or "",
                "ExecutionDate": row.get("execution_date") or "",
                "ValidationWarnings": row.get("validation_warnings") or "",
            }
        )

    return portfolio_rows


def gr_trade_cost_total(row: dict[str, object]) -> Decimal:
    fee = row.get("fee") if isinstance(row.get("fee"), Decimal) else None
    handling = row.get("handling_costs") if isinstance(row.get("handling_costs"), Decimal) else None
    return gr_zero_if_none(fee) + gr_zero_if_none(handling)


def gr_trade_order_number(row: dict[str, object]) -> str:
    description = str(row.get("description") or "")
    match = GR_ORDER_RE.search(description)
    return match.group(1) if match else ""


def gr_cli_trade_cost_description(row: dict[str, object]) -> str:
    order_number = gr_trade_order_number(row)
    product = str(row.get("product") or row.get("bullion") or "")
    action = str(row.get("action") or "")
    fee = row.get("fee") if isinstance(row.get("fee"), Decimal) else None
    handling = row.get("handling_costs") if isinstance(row.get("handling_costs"), Decimal) else None
    execution_date = str(row.get("execution_date") or "")

    parts = ["GoldRepublic transactiekosten"]
    if order_number:
        parts[0] += f" order {order_number}"
    if product:
        parts.append(product)
    if action:
        parts.append(action)
    if fee is not None and fee != 0:
        parts.append(f"Fee {gr_money_to_csv(fee)}")
    if handling is not None and handling != 0:
        parts.append(f"Handling {gr_money_to_csv(handling)}")
    if execution_date:
        parts.append(f"executed {execution_date}")

    return " | ".join(parts)


def gr_build_cli_rows(
    raw_rows: list[dict[str, object]],
    account_key: str,
    cost_main_category: str,
    trade_cost_sub_category: str,
    storage_cost_sub_category: str,
) -> list[dict[str, object]]:
    cli_rows: list[dict[str, object]] = []

    for row in raw_rows:
        transaction_type = str(row.get("transaction_type") or "")
        balance = row.get("balance_eur") if isinstance(row.get("balance_eur"), Decimal) else None

        if transaction_type in {"Savings Order", "Market Order"}:
            cost_total = gr_trade_cost_total(row)
            if cost_total <= 0:
                continue

            cli_rows.append(
                {
                    "Date": gr_import_date(str(row["date"])),
                    "AccountIban": account_key,
                    "Type": "Costs",
                    "Description": gr_cli_trade_cost_description(row),
                    "Amount": cost_total,
                    "MoneyIn": Decimal("0"),
                    "MoneyOut": cost_total,
                    "Balance": balance,
                    "CounterAccount": "",
                    "Direction": "Af",
                    "MainCategory": cost_main_category,
                    "SubCategory": trade_cost_sub_category,
                }
            )

        elif transaction_type == "Cost Order":
            amount = gr_abs_decimal(row.get("amount_eur") if isinstance(row.get("amount_eur"), Decimal) else None)
            if amount <= 0:
                continue

            cli_rows.append(
                {
                    "Date": gr_import_date(str(row["date"])),
                    "AccountIban": account_key,
                    "Type": "Costs",
                    "Description": f"GoldRepublic bewaarkosten | {row.get('description') or ''}",
                    "Amount": amount,
                    "MoneyIn": Decimal("0"),
                    "MoneyOut": amount,
                    "Balance": balance,
                    "CounterAccount": "",
                    "Direction": "Af",
                    "MainCategory": cost_main_category,
                    "SubCategory": storage_cost_sub_category,
                }
            )

    return cli_rows


def gr_format_rows(
    rows: list[dict[str, object]],
    columns: list[str],
    money_columns: set[str],
    decimal_columns: set[str],
) -> list[dict[str, str]]:
    formatted_rows: list[dict[str, str]] = []

    for row in rows:
        formatted: dict[str, str] = {}
        for column in columns:
            value = row.get(column, "")
            if value is None:
                formatted[column] = ""
            elif isinstance(value, Decimal):
                if column in money_columns:
                    formatted[column] = gr_money_to_csv(value)
                elif column in decimal_columns:
                    formatted[column] = gr_decimal_value_to_csv(value)
                else:
                    formatted[column] = gr_decimal_value_to_csv(value)
            else:
                formatted[column] = str(value)
        formatted_rows.append(formatted)

    return formatted_rows


def gr_write_csv(
    rows: list[dict[str, object]],
    columns: list[str],
    path: Path,
    money_columns: set[str],
    decimal_columns: set[str],
) -> None:
    formatted = gr_format_rows(rows, columns, money_columns, decimal_columns)
    write_dict_rows_csv(path, columns, formatted)


def process_goldrepublic_pdf(
    pdf_path: Path,
    output_dir: Path,
    account_key: str | None = None,
    prefix: str | None = None,
    cost_main_category: str = "Investeren",
    trade_cost_sub_category: str = "Transactiekosten",
    storage_cost_sub_category: str = "Bewaarkosten",
) -> ProcessResult:
    account_number = account_key or gr_extract_account_number(pdf_path)
    if not account_number or account_number == "unknown":
        raise StatementParseError("GoldRepublic Account Number niet gevonden in PDF. Geef eventueel account-key mee.")

    raw_rows = gr_parse_pdf(pdf_path, account_number)
    if not raw_rows:
        raise StatementParseError("Geen GoldRepublic-transacties gevonden onder het kopje Transactions.")

    file_prefix = prefix or gr_build_prefix(pdf_path, account_number, raw_rows)
    output_dir.mkdir(parents=True, exist_ok=True)

    raw_file = output_dir / f"{file_prefix}-raw-transactions.csv"
    portfolio_file = output_dir / f"{file_prefix}-portfolio-import.csv"
    cli_file = output_dir / f"{file_prefix}-cli-import.csv"

    portfolio_rows = gr_build_portfolio_rows(raw_rows, account_number)
    cli_rows = gr_build_cli_rows(
        raw_rows,
        account_number,
        cost_main_category,
        trade_cost_sub_category,
        storage_cost_sub_category,
    )

    gr_write_csv(raw_rows, GR_RAW_COLUMNS, raw_file, GR_RAW_MONEY_COLUMNS, GR_RAW_DECIMAL_COLUMNS)
    gr_write_csv(portfolio_rows, GR_PORTFOLIO_COLUMNS, portfolio_file, GR_IMPORT_MONEY_COLUMNS, GR_IMPORT_DECIMAL_COLUMNS)
    gr_write_csv(cli_rows, GR_CLI_COLUMNS, cli_file, GR_IMPORT_MONEY_COLUMNS, set())

    warnings = [str(row.get("validation_warnings")) for row in raw_rows if row.get("validation_warnings")]
    statement_end_date = file_prefix.split("-", 1)[0]

    return ProcessResult(
        source="GoldRepublic",
        account=account_number,
        statement_end_date=statement_end_date,
        files=[raw_file, portfolio_file, cli_file],
        counts={
            "raw_rows": len(raw_rows),
            "portfolio_import_rows": len(portfolio_rows),
            "cli_import_rows": len(cli_rows),
            "validation_warnings": len(warnings),
        },
        warnings=warnings,
    )


# ============================================================
# Nationale-Nederlanden parser
# Spaarrekeningen hebben geen broker-/portfolio-component.
# ============================================================

NN_SOURCE_SYSTEM = "Nationale-Nederlanden"
NN_IBAN_RE = re.compile(r"(?P<iban>NL\d{2}[A-Z]{4}\d{10})", re.IGNORECASE)
NN_ACCOUNT_RE = re.compile(
    r"Rekeningnummer\s+(?P<iban>NL\s*\d{2}(?:\s*[A-Z]){4}(?:\s*\d){10})",
    re.IGNORECASE,
)
NN_DATE_RE = r"\d{2}[-/]\d{2}[-/]\d{4}"
NN_TRANSACTION_START_RE = re.compile(rf"^(?P<date>{NN_DATE_RE})\s+(?P<rest>.+)$")
NN_DIRECTION_RE = re.compile(r"\s+(?P<direction>Bij|Af)\s+(?=(?:EUR|€))", re.IGNORECASE)
NN_PERIOD_END_RE = re.compile(rf"Datum\s+t/m\s+(?P<date>{NN_DATE_RE})", re.IGNORECASE)
NN_MONEY_RE = re.compile(
    r"(?P<value>(?:EUR|€)?\s*[+-]?\s*\d[\d.,]*[.,]\d{2}\s*[+-]?)",
    re.IGNORECASE,
)


def nn_parse_money(value: str) -> Decimal:
    text = gr_clean_text(value).upper().replace("EUR", "").replace("€", "").replace(" ", "")
    trailing_sign = text[-1:] if text[-1:] in {"+", "-"} else ""
    if trailing_sign:
        text = text[:-1]

    last_dot = text.rfind(".")
    last_comma = text.rfind(",")
    if last_dot >= 0 and last_comma >= 0:
        if last_comma > last_dot:
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif last_comma >= 0:
        text = text.replace(".", "").replace(",", ".")

    if trailing_sign == "-":
        text = "-" + text.lstrip("+-")
    elif trailing_sign == "+":
        text = text.lstrip("+-")

    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise StatementParseError(f"Kan NN-bedrag niet parsen: {value!r}") from exc


def nn_money_has_explicit_sign(value: str) -> bool:
    text = gr_clean_text(value).upper().replace("EUR", "").replace("€", "").replace(" ", "")
    return text.startswith(("+", "-")) or text.endswith(("+", "-"))


def nn_import_date(value: str) -> str:
    normalized = value.replace("/", "-")
    return datetime.strptime(normalized, "%d-%m-%Y").strftime("%d %b %Y")


def nn_extract_iban(text: str) -> str:
    match = NN_ACCOUNT_RE.search(text)
    if match:
        return re.sub(r"\s+", "", match.group("iban")).upper()

    match = NN_IBAN_RE.search(text.replace(" ", ""))
    if not match:
        raise StatementParseError("NN-IBAN kon niet worden gevonden in de PDF.")
    return match.group("iban").upper()


def nn_extract_statement_end_date(text: str, source_dates: list[datetime]) -> str:
    match = NN_PERIOD_END_RE.search(text)
    if match:
        return datetime.strptime(match.group("date").replace("/", "-"), "%d-%m-%Y").strftime("%Y%m%d")
    return max(source_dates).strftime("%Y%m%d")


def nn_extract_transaction_lines(pdf_path: Path) -> list[str]:
    lines: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            lines.extend(gr_clean_text(line) for line in text.splitlines() if gr_clean_text(line))
    return lines


def nn_parse_transactions(pdf_path: Path) -> tuple[str, str, list[dict[str, object]], list[str]]:
    text = gr_extract_pdf_text(pdf_path)
    iban = nn_extract_iban(text)
    lines = nn_extract_transaction_lines(pdf_path)
    rows: list[dict[str, object]] = []
    warnings: list[str] = []

    for line in lines:
        transaction_match = NN_TRANSACTION_START_RE.match(line)
        if not transaction_match:
            continue

        date_value = transaction_match.group("date")
        rest = transaction_match.group("rest")
        money_matches = list(NN_MONEY_RE.finditer(rest))
        if not money_matches:
            continue

        direction_match = NN_DIRECTION_RE.search(rest)
        amount_text = money_matches[-2].group("value") if len(money_matches) >= 2 else money_matches[-1].group("value")
        amount = nn_parse_money(amount_text)
        if direction_match:
            amount = abs(amount) if direction_match.group("direction").lower() == "bij" else -abs(amount)
        balance = nn_parse_money(money_matches[-1].group("value")) if len(money_matches) >= 2 else None
        description_end = direction_match.start() if direction_match else money_matches[0].start()
        description_source = gr_clean_text(rest[:description_end])
        counter_match = NN_IBAN_RE.match(description_source.replace(" ", ""))
        counter_account = counter_match.group("iban").upper() if counter_match else ""
        description = description_source
        if counter_account:
            description = gr_clean_text(re.sub(rf"^{re.escape(counter_account)}\s*", "", description_source, flags=re.IGNORECASE))
        if not description:
            description = "NN-mutatie"

        type_value = "Interest" if re.search(r"\brente", description, re.IGNORECASE) else "Transfer"
        main_category = "Inkomsten" if type_value == "Interest" and amount > 0 else ""
        sub_category = "Rente" if type_value == "Interest" and amount > 0 else ""

        rows.append(
            {
                "Date": nn_import_date(date_value),
                "AccountIban": iban,
                "Type": type_value,
                "Description": description,
                "Amount": abs(amount),
                "MoneyIn": amount if amount > 0 else Decimal("0"),
                "MoneyOut": abs(amount) if amount < 0 else Decimal("0"),
                "Balance": balance,
                "CounterAccount": counter_account,
                "Direction": gr_direction_from_amount(amount),
                "MainCategory": main_category,
                "SubCategory": sub_category,
                "_source_date": date_value,
                "_signed_amount": amount,
                "_explicit_sign": bool(direction_match) or nn_money_has_explicit_sign(amount_text),
            }
        )

    if not rows:
        raise StatementParseError(
            "Geen NN-transacties gevonden. Controleer of dit een tekst-PDF met datum, bedrag en eventueel saldo per regel is."
        )

    source_dates = [
        datetime.strptime(str(row["_source_date"]).replace("/", "-"), "%d-%m-%Y") for row in rows
    ]
    ascending = source_dates[0] <= source_dates[-1]

    for index, row in enumerate(rows):
        if row.get("_explicit_sign"):
            continue

        reference_index = index - 1 if ascending else index + 1
        if reference_index < 0 or reference_index >= len(rows):
            warnings.append(f"Richting kon niet uit saldo worden afgeleid voor {row['Date']}: {row['Description']}.")
            continue

        balance = row.get("Balance")
        reference_balance = rows[reference_index].get("Balance")
        if not isinstance(balance, Decimal) or not isinstance(reference_balance, Decimal):
            warnings.append(f"Richting kon niet uit saldo worden afgeleid voor {row['Date']}: {row['Description']}.")
            continue

        row["_signed_amount"] = balance - reference_balance

    for row in rows:
        amount = row["_signed_amount"]
        if not isinstance(amount, Decimal):
            continue
        row["Amount"] = abs(amount)
        row["MoneyIn"] = amount if amount > 0 else Decimal("0")
        row["MoneyOut"] = abs(amount) if amount < 0 else Decimal("0")
        row["Direction"] = gr_direction_from_amount(amount)
        if row["Type"] == "Interest" and amount > 0:
            row["MainCategory"] = "Inkomsten"
            row["SubCategory"] = "Rente"
        elif row["Type"] == "Interest":
            row["MainCategory"] = ""
            row["SubCategory"] = ""

    for index, row in enumerate(rows):
        reference_index = index - 1 if ascending else index + 1
        if reference_index < 0 or reference_index >= len(rows):
            continue
        balance = row.get("Balance")
        reference_balance = rows[reference_index].get("Balance")
        amount = row.get("_signed_amount")
        if not all(isinstance(value, Decimal) for value in (balance, reference_balance, amount)):
            continue
        if not gr_money_equal(reference_balance + amount, balance):
            warnings.append(
                f"Saldocontrole wijkt af rond {row['Date']}: bedrag {gr_money_to_csv(amount)}."
            )

    statement_end_date = nn_extract_statement_end_date(text, source_dates)
    return iban, statement_end_date, rows, warnings


def process_nn_pdf(pdf_path: Path, output_dir: Path) -> ProcessResult:
    iban, statement_end_date, rows, warnings = nn_parse_transactions(pdf_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_file = output_dir / f"{statement_end_date}-NN-{iban}-cli-import.csv"

    gr_write_csv(rows, GR_CLI_COLUMNS, output_file, GR_IMPORT_MONEY_COLUMNS, set())

    return ProcessResult(
        source=NN_SOURCE_SYSTEM,
        account=iban,
        statement_end_date=statement_end_date,
        files=[output_file],
        counts={
            "cli_import_rows": len(rows),
            "validation_warnings": len(warnings),
        },
        warnings=warnings,
    )


# ============================================================
# ING Creditcard parser
# Creditcards hebben geen broker-/portfolio-component.
# ============================================================

ING_CC_SOURCE_SYSTEM = "ING Creditcard"
ING_CC_PERIOD_RE = re.compile(
    rf"(?P<start>{NN_DATE_RE})\s+t/m\s+(?P<end>{NN_DATE_RE})",
    re.IGNORECASE,
)
ING_CC_AGREEMENT_RE = re.compile(
    r"Overeenkomstnummer(?:\s+Periode)?\s+(?P<number>\d{4}\s+\d{4}\s+\d{4})",
    re.IGNORECASE,
)
ING_CC_TRANSACTION_RE = re.compile(
    rf"^(?P<date>{NN_DATE_RE})\s+"
    r"(?P<description>.+?)\s+"
    r"(?P<transaction_type>Betaling|Incasso|Correctie|Terugbetaling|Geldopname|Kosten)\s+"
    r"(?P<amount>[+-]\s*\d[\d.,]*[.,]\d{2})$",
    re.IGNORECASE,
)
ING_CC_DETAIL_PREFIXES = (
    "Transactiedatum:",
    "Bedrag:",
    "Koers:",
    "Koersopslag",
)


def ing_cc_extract_text_and_lines(pdf_path: Path) -> tuple[str, list[str]]:
    page_texts: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_texts.append(page.extract_text() or "")
    text = "\n".join(page_texts)
    lines = [gr_clean_text(line) for line in text.splitlines() if gr_clean_text(line)]
    return text, lines


def ing_cc_extract_agreement_number(text: str) -> str:
    match = ING_CC_AGREEMENT_RE.search(text)
    if not match:
        raise StatementParseError("ING Creditcard-overeenkomstnummer kon niet worden gevonden in de PDF.")
    return re.sub(r"\s+", "", match.group("number"))


def ing_cc_extract_statement_end_date(text: str) -> str:
    match = ING_CC_PERIOD_RE.search(text)
    if not match:
        raise StatementParseError("ING Creditcard-einddatum kon niet uit de afschriftperiode worden gelezen.")
    return datetime.strptime(match.group("end").replace("/", "-"), "%d-%m-%Y").strftime("%Y%m%d")


def ing_cc_is_noise_line(line: str) -> bool:
    return (
        line.startswith("Kaartnummer:")
        or line.startswith("Afschrift Creditcard")
        or line.startswith("Geboekt op ")
        or line.startswith("Overeenkomstnummer")
        or line.startswith("Pagina ")
        or line.startswith("pagina")
        or line.startswith("Dit product valt")
        or line.startswith("ING Bank N.V.")
        or line.startswith("This ING message")
        or line.endswith("A-CCRTR01")
        or line.endswith("20SPYAP-A")
    )


def ing_cc_type(transaction_type: str) -> str:
    if transaction_type.lower() in {"incasso", "correctie", "terugbetaling"}:
        return "Transfer"
    if transaction_type.lower() == "kosten":
        return "Costs"
    return "Card Transaction"


def ing_cc_parse_transactions(pdf_path: Path) -> tuple[str, str, list[dict[str, object]], list[str]]:
    text, lines = ing_cc_extract_text_and_lines(pdf_path)
    agreement_number = ing_cc_extract_agreement_number(text)
    statement_end_date = ing_cc_extract_statement_end_date(text)
    account_key = f"INGCC-{agreement_number}"
    parsed: list[dict[str, object]] = []

    index = 0
    while index < len(lines):
        match = ING_CC_TRANSACTION_RE.match(lines[index])
        if not match:
            index += 1
            continue

        amount = nn_parse_money(match.group("amount"))
        description_parts = [gr_clean_text(match.group("description"))]
        index += 1

        while index < len(lines) and not ING_CC_TRANSACTION_RE.match(lines[index]):
            detail_line = lines[index]
            if any(detail_line.startswith(prefix) for prefix in ING_CC_DETAIL_PREFIXES):
                description_parts.append(detail_line)
            elif not ing_cc_is_noise_line(detail_line):
                break
            index += 1

        transaction_type = match.group("transaction_type")
        parsed.append(
            {
                "Date": nn_import_date(match.group("date")),
                "AccountIban": account_key,
                "Type": ing_cc_type(transaction_type),
                "Description": " | ".join(description_parts),
                "Amount": abs(amount),
                "MoneyIn": amount if amount > 0 else Decimal("0"),
                "MoneyOut": abs(amount) if amount < 0 else Decimal("0"),
                "Balance": "",
                "CounterAccount": "",
                "Direction": gr_direction_from_amount(amount),
                "MainCategory": "",
                "SubCategory": "",
                "_signed_amount": amount,
            }
        )

    if not parsed:
        raise StatementParseError("Geen ING Creditcard-transacties gevonden in de PDF.")

    warnings: list[str] = []
    net_amount = sum(
        (row["_signed_amount"] for row in parsed if isinstance(row.get("_signed_amount"), Decimal)),
        Decimal("0"),
    )
    if not gr_money_equal(net_amount, Decimal("0")):
        warnings.append(f"Afschrifttotaal sluit niet op nul; netto verschil: {gr_money_to_csv(net_amount)}.")

    return account_key, statement_end_date, parsed, warnings


def process_ing_creditcard_pdf(pdf_path: Path, output_dir: Path) -> ProcessResult:
    account_key, statement_end_date, rows, warnings = ing_cc_parse_transactions(pdf_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_file = output_dir / f"{statement_end_date}-INGCC-{account_key.removeprefix('INGCC-')}-cli-import.csv"

    gr_write_csv(rows, GR_CLI_COLUMNS, output_file, GR_IMPORT_MONEY_COLUMNS, set())

    return ProcessResult(
        source=ING_CC_SOURCE_SYSTEM,
        account=account_key,
        statement_end_date=statement_end_date,
        files=[output_file],
        counts={
            "cli_import_rows": len(rows),
            "validation_warnings": len(warnings),
        },
        warnings=warnings,
    )


# ============================================================
# OpenBank betaalrekening parser
# Betaalrekeningen hebben geen broker-/portfolio-component.
# ============================================================

OPENBANK_SOURCE_SYSTEM = "OpenBank Betaalrekening"
OPENBANK_ACCOUNT_RE = re.compile(
    r"(?:OPEN BETAALREKENING\)\s+(?P<domestic>\d{4}\s+\d{4}\s+\d{2}\s+\d{10})|Rekeningnummer:\s*(?P<iban>ES\d{22}))",
    re.IGNORECASE,
)
OPENBANK_DATE_RE = r"(?:\d{2}[-/]\d{2}[-/]\d{4}|\d{4}[-/]\d{2}[-/]\d{2})"
OPENBANK_TRANSACTION_START_RE = re.compile(
    rf"^(?P<transaction_date>{OPENBANK_DATE_RE})\s+(?P<value_date>{OPENBANK_DATE_RE})(?P<rest>.*)$"
)
OPENBANK_TRANSACTION_LINE_RE = re.compile(
    rf"^(?P<prefix>.*?)(?P<transaction_date>{OPENBANK_DATE_RE})\s+(?P<value_date>{OPENBANK_DATE_RE})\s+(?P<rest>.*)$"
)
OPENBANK_MONEY_RE = re.compile(r"[+-]?\d[\d.]*[.,]\d{1,2}\s*(?:EUR)?", re.IGNORECASE)
OPENBANK_CONCEPT_START_RE = re.compile(
    r"^(OVERBOEKING|ONMIDDELLIJKE OVERBOEKING|OVERDRACHT)\b",
    re.IGNORECASE,
)
OPENBANK_DUTCH_MONTHS = {
    "januari": "01",
    "februari": "02",
    "maart": "03",
    "april": "04",
    "mei": "05",
    "juni": "06",
    "juli": "07",
    "augustus": "08",
    "september": "09",
    "oktober": "10",
    "november": "11",
    "december": "12",
}


def openbank_extract_text_and_lines(pdf_path: Path) -> tuple[str, list[str]]:
    page_texts: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_texts.append(page.extract_text() or "")
    text = "\n".join(page_texts)
    lines = [gr_clean_text(line) for line in text.splitlines() if gr_clean_text(line)]
    return text, lines


def openbank_extract_account_key(text: str) -> str:
    match = OPENBANK_ACCOUNT_RE.search(text)
    if not match:
        raise StatementParseError("OpenBank-rekeningnummer kon niet worden gevonden in de PDF.")
    if match.group("domestic"):
        account_number = re.sub(r"\s+", "", match.group("domestic"))
    else:
        iban = match.group("iban").upper()
        account_number = iban[4:]
    return f"OPENBANK-{account_number}"


def openbank_extract_statement_end_date(pdf_path: Path, source_dates: list[datetime]) -> str:
    month_year_match = re.search(
        r"tot en met\s+(?P<month>[A-Za-z]+)\s+(?P<year>\d{4})",
        pdf_path.name,
        re.IGNORECASE,
    )
    if month_year_match:
        month = OPENBANK_DUTCH_MONTHS.get(month_year_match.group("month").lower())
        if month:
            year = int(month_year_match.group("year"))
            month_number = int(month)
            return f"{year}{month}{calendar.monthrange(year, month_number)[1]:02d}"

    match = re.search(
        r"tot en met\s+(?P<day>\d{1,2})\s+(?P<month>[A-Za-z]+)\s+(?P<year>\d{4})",
        pdf_path.name,
        re.IGNORECASE,
    )
    if match:
        month = OPENBANK_DUTCH_MONTHS.get(match.group("month").lower())
        if month:
            return f"{match.group('year')}{month}{int(match.group('day')):02d}"
    return max(source_dates).strftime("%Y%m%d")


def openbank_parse_source_date(value: str) -> datetime:
    normalized = value.replace("/", "-")
    if re.match(r"^\d{4}-\d{2}-\d{2}$", normalized):
        return datetime.strptime(normalized, "%Y-%m-%d")
    return datetime.strptime(normalized, "%d-%m-%Y")


def openbank_import_date(value: str) -> str:
    return openbank_parse_source_date(value).strftime("%d %b %Y")


def openbank_transaction_blocks(lines: list[str]) -> list[list[str]]:
    blocks: list[list[str]] = []
    current: list[str] = []
    in_table = False

    for line in lines:
        if line.startswith("Transactiedatum Valutadatum"):
            in_table = True
            continue
        if not in_table:
            continue
        if line.startswith("En voor de goede orde") or line.startswith("Pagina:"):
            break

        if OPENBANK_TRANSACTION_START_RE.match(line):
            if current:
                blocks.append(current)
            current = [line]
        elif current:
            current.append(line)

    if current:
        blocks.append(current)
    return blocks


def openbank_is_table_header(line: str) -> bool:
    return (
        line.startswith("Transactiedatum Valutadatum")
        or line.startswith("datum Valutadatum")
        or line.startswith("Transactie")
    )


def openbank_is_table_end(line: str) -> bool:
    return line.startswith("En voor de goede orde") or line.startswith("Pagina:")


def openbank_parse_transaction_line(
    line: str,
    pending_description: list[str],
    account_key: str,
) -> dict[str, object] | None:
    match = OPENBANK_TRANSACTION_LINE_RE.match(line)
    if not match:
        return None

    prefix = gr_clean_text(match.group("prefix"))
    rest = gr_clean_text(match.group("rest"))
    content = gr_clean_text(" ".join(part for part in [*pending_description, prefix, rest] if part))
    money_matches = list(OPENBANK_MONEY_RE.finditer(content))
    if len(money_matches) < 2:
        return None

    amount = nn_parse_money(money_matches[-2].group(0))
    balance = nn_parse_money(money_matches[-1].group(0))
    before_amount = gr_clean_text(content[: money_matches[-2].start()])
    after_balance = gr_clean_text(content[money_matches[-1].end() :])
    description = " ".join(part for part in [before_amount, after_balance] if part).strip()
    if not description:
        description = "OpenBank-mutatie"

    return {
        "Date": openbank_import_date(match.group("transaction_date")),
        "AccountIban": account_key,
        "Type": "Transfer",
        "Description": description,
        "Amount": abs(amount),
        "MoneyIn": amount if amount > 0 else Decimal("0"),
        "MoneyOut": abs(amount) if amount < 0 else Decimal("0"),
        "Balance": balance,
        "CounterAccount": "",
        "Direction": gr_direction_from_amount(amount),
        "MainCategory": "",
        "SubCategory": "",
        "_source_date": match.group("transaction_date"),
        "_signed_amount": amount,
    }


def openbank_parse_transaction_blocks(lines: list[str], account_key: str) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []

    for block in openbank_transaction_blocks(lines):
        first_line_match = OPENBANK_TRANSACTION_START_RE.match(block[0])
        if not first_line_match:
            continue

        content_parts = [first_line_match.group("rest").strip()]
        content_parts.extend(block[1:])
        content = gr_clean_text(" ".join(part for part in content_parts if part))
        money_matches = list(OPENBANK_MONEY_RE.finditer(content))
        if len(money_matches) < 2:
            continue

        amount = nn_parse_money(money_matches[-2].group(0))
        balance = nn_parse_money(money_matches[-1].group(0))
        before_amount = gr_clean_text(content[: money_matches[-2].start()])
        after_balance = gr_clean_text(content[money_matches[-1].end() :])
        description = " ".join(part for part in [before_amount, after_balance] if part).strip()
        if not description:
            description = "OpenBank-mutatie"

        rows.append(
            {
                "Date": openbank_import_date(first_line_match.group("transaction_date")),
                "AccountIban": account_key,
                "Type": "Transfer",
                "Description": description,
                "Amount": abs(amount),
                "MoneyIn": amount if amount > 0 else Decimal("0"),
                "MoneyOut": abs(amount) if amount < 0 else Decimal("0"),
                "Balance": balance,
                "CounterAccount": "",
                "Direction": gr_direction_from_amount(amount),
                "MainCategory": "",
                "SubCategory": "",
                "_source_date": first_line_match.group("transaction_date"),
                "_signed_amount": amount,
            }
        )

    return rows


def openbank_parse_transactions(pdf_path: Path) -> tuple[str, str, list[dict[str, object]], list[str]]:
    text, lines = openbank_extract_text_and_lines(pdf_path)
    account_key = openbank_extract_account_key(text)
    rows: list[dict[str, object]] = []
    pending_description: list[str] = []
    in_table = False

    for line in lines:
        if openbank_is_table_header(line):
            in_table = True
            pending_description = []
            continue
        if not in_table:
            continue
        if openbank_is_table_end(line):
            break

        row = openbank_parse_transaction_line(line, pending_description, account_key)
        if row is not None:
            rows.append(row)
            pending_description = []
            continue

        if not line:
            continue

        if rows and not OPENBANK_CONCEPT_START_RE.match(line):
            rows[-1]["Description"] = gr_clean_text(f"{rows[-1]['Description']} {line}")
        else:
            pending_description.append(line)

    block_rows = openbank_parse_transaction_blocks(lines, account_key)
    if len(block_rows) > len(rows):
        rows = block_rows

    if not rows:
        raise StatementParseError("Geen OpenBank-transacties gevonden in de PDF.")

    warnings: list[str] = []
    source_dates = [
        openbank_parse_source_date(str(row["_source_date"])) for row in rows
    ]
    ascending = source_dates[0] <= source_dates[-1]

    for index, row in enumerate(rows):
        reference_index = index - 1 if ascending else index + 1
        if reference_index < 0 or reference_index >= len(rows):
            continue

        balance = row.get("Balance")
        reference_balance = rows[reference_index].get("Balance")
        amount = row.get("_signed_amount")
        if not all(isinstance(value, Decimal) for value in (balance, reference_balance, amount)):
            continue
        if not gr_money_equal(reference_balance + amount, balance):
            warnings.append(
                f"Saldocontrole wijkt af rond {row['Date']}: bedrag {gr_money_to_csv(amount)}."
            )

    statement_end_date = openbank_extract_statement_end_date(pdf_path, source_dates)
    return account_key, statement_end_date, rows, warnings


def process_openbank_pdf(pdf_path: Path, output_dir: Path) -> ProcessResult:
    account_key, statement_end_date, rows, warnings = openbank_parse_transactions(pdf_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    account_suffix = account_key.removeprefix("OPENBANK-")
    output_file = output_dir / f"{statement_end_date}-OPENBANK-{account_suffix}-cli-import.csv"

    gr_write_csv(rows, GR_CLI_COLUMNS, output_file, GR_IMPORT_MONEY_COLUMNS, set())

    return ProcessResult(
        source=OPENBANK_SOURCE_SYSTEM,
        account=account_key,
        statement_end_date=statement_end_date,
        files=[output_file],
        counts={
            "cli_import_rows": len(rows),
            "validation_warnings": len(warnings),
        },
        warnings=warnings,
    )


# ============================================================
# Swissquote EUR transaction statements
# ============================================================

SWQ_SOURCE_SYSTEM = "Swissquote"
SWQ_IBAN_RE = re.compile(r"\bIBAN:\s*((?:CH\d{2}\s*)[A-Z0-9\s]{15,24})\s*\(CHF\)", re.IGNORECASE)
SWQ_TRANSACTION_RE = re.compile(
    r"^(?P<date>\d{2}\.\d{2}\.\d{4})\s+(?P<reference>\d+)\s+(?P<rest>.+)$"
)
SWQ_EUR_MONEY_RE = re.compile(r"[+-]?\d[\d.,]*\s*EUR\b", re.IGNORECASE)
SWQ_DATE_RE = re.compile(r"\b\d{2}\.\d{2}\.\d{4}\b")
SWQ_COUNTER_IBAN_RE = re.compile(r"\bIBAN:\s*([A-Z]{2}\d{2}[A-Z0-9 ]{11,30})\b", re.IGNORECASE)


def swq_parse_transactions(pdf_path: Path) -> tuple[str, str, list[dict[str, object]], list[str]]:
    text, lines = openbank_extract_text_and_lines(pdf_path)
    iban_match = SWQ_IBAN_RE.search(text)
    if not iban_match:
        raise StatementParseError("Swissquote-IBAN kon niet worden gevonden in de PDF.")
    account_key = f"SWQ-{re.sub(r'\s+', '', iban_match.group(1)).upper()}"

    period_match = re.search(
        r"(?P<start>\d{2}\.\d{2}\.\d{4})\s+to\s+(?P<end>\d{2}\.\d{2}\.\d{4})",
        text,
        re.IGNORECASE,
    )
    if not period_match:
        raise StatementParseError("Swissquote-afschriftperiode kon niet worden gelezen.")
    statement_end_date = datetime.strptime(period_match.group("end"), "%d.%m.%Y").strftime("%Y%m%d")

    chf_closing_match = re.search(r"Closing balance\s+([\d.,]+)\s+CHF\b", text, re.IGNORECASE)
    chf_closing = nn_parse_money(chf_closing_match.group(1)) if chf_closing_match else None
    eur_summary_match = re.search(
        r"Opening balance\s+Credit\s+Debit\s+Closing balance\s*"
        r"([\d.,]+)\s+EUR\s+([\d.,]+)\s+EUR\s+([\d.,]+)\s+EUR\s+([\d.,]+)\s+EUR",
        text,
        re.IGNORECASE,
    )
    eur_opening = nn_parse_money(eur_summary_match.group(1)) if eur_summary_match else None
    eur_closing = nn_parse_money(eur_summary_match.group(4)) if eur_summary_match else None

    rows: list[dict[str, object]] = []
    detail_lines: list[str] = []

    def attach_details(row: dict[str, object], details: list[str]) -> None:
        counter_iban = ""
        kept_details: list[str] = []
        for detail in details:
            iban_match = SWQ_COUNTER_IBAN_RE.search(detail)
            if iban_match:
                counter_iban = re.sub(r"\s+", "", iban_match.group(1)).upper()
            else:
                kept_details.append(detail)
        if counter_iban:
            row["CounterAccount"] = counter_iban
        if kept_details:
            row["Description"] = gr_clean_text(f"{row['Description']} | {' | '.join(kept_details)}")

    for line in lines:
        if rows and line.lower().startswith(("distribution fees", "this printed document", "e&oe", "swissquote bank ltd")):
            break
        match = SWQ_TRANSACTION_RE.match(line)
        if not match:
            if rows and line:
                detail_lines.append(line)
            continue
        if detail_lines and rows:
            attach_details(rows[-1], detail_lines)
        detail_lines = []
        content = match.group("rest")
        money_matches = list(SWQ_EUR_MONEY_RE.finditer(content))
        if len(money_matches) < 2:
            continue
        amount = nn_parse_money(money_matches[-2].group(0))
        balance = nn_parse_money(money_matches[-1].group(0))
        description = gr_clean_text(content[:money_matches[-2].start()])
        value_date_match = SWQ_DATE_RE.search(content, money_matches[-2].end())
        context_parts = ["Swissquote EUR-transactie (rekeningreferentie CHF"]
        if eur_opening is not None:
            context_parts.append(f"opening balance EUR {gr_money_to_csv(eur_opening)}")
        if eur_closing is not None:
            context_parts.append(f"closing balance EUR {gr_money_to_csv(eur_closing)}")
        if chf_closing is not None:
            context_parts.append(f"closing balance CHF {gr_money_to_csv(chf_closing)}")
        context = "; ".join(context_parts) + ")"
        description_parts = [context, f"reference {match.group('reference')}"]
        if value_date_match:
            value_date = datetime.strptime(value_date_match.group(0), "%d.%m.%Y").strftime("%d %b %Y")
            description_parts.append(f"value date {value_date}")
        if description:
            description_parts.append(description)
        rows.append(
            {
                "Date": datetime.strptime(match.group("date"), "%d.%m.%Y").strftime("%d %b %Y"),
                "AccountIban": account_key,
                "Type": "Transfer",
                "Description": " | ".join(description_parts),
                "Amount": abs(amount),
                "MoneyIn": amount if amount > 0 else Decimal("0"),
                "MoneyOut": abs(amount) if amount < 0 else Decimal("0"),
                "Balance": balance,
                "CounterAccount": "",
                "Direction": gr_direction_from_amount(amount),
                "MainCategory": "",
                "SubCategory": "",
                "_signed_amount": amount,
            }
        )
    if detail_lines and rows:
        attach_details(rows[-1], detail_lines)

    if not rows:
        raise StatementParseError("Geen Swissquote-EUR-transacties gevonden in de PDF.")

    warnings: list[str] = []
    net_amount = sum(
        (row["_signed_amount"] for row in rows if isinstance(row.get("_signed_amount"), Decimal)),
        Decimal("0"),
    )
    if eur_closing is not None and not gr_money_equal(net_amount, eur_closing):
        warnings.append(
            f"EUR-saldocontrole wijkt af: transacties {gr_money_to_csv(net_amount)}, "
            f"closing balance {gr_money_to_csv(eur_closing)}."
        )
    return account_key, statement_end_date, rows, warnings


def process_swissquote_pdf(pdf_path: Path, output_dir: Path) -> ProcessResult:
    account_key, statement_end_date, rows, warnings = swq_parse_transactions(pdf_path)
    output_dir.mkdir(parents=True, exist_ok=True)
    account_suffix = account_key.removeprefix("SWQ-")
    output_file = output_dir / f"{statement_end_date}-SWQ-{account_suffix}-cli-import.csv"
    gr_write_csv(rows, GR_CLI_COLUMNS, output_file, GR_IMPORT_MONEY_COLUMNS, set())
    return ProcessResult(
        source=SWQ_SOURCE_SYSTEM,
        account=account_key,
        statement_end_date=statement_end_date,
        files=[output_file],
        counts={"cli_import_rows": len(rows), "validation_warnings": len(warnings)},
        warnings=warnings,
    )


# ============================================================
# Detectie, CLI en UI
# ============================================================

SOURCE_AUTO = "Auto"
SOURCE_TR = "Trade Republic"
SOURCE_GR = "GoldRepublic"
SOURCE_NN = "Nationale-Nederlanden"
SOURCE_ING_CC = "ING Creditcard"
SOURCE_OPENBANK = "OpenBank Betaalrekening"
SOURCE_SWQ = "Swissquote"
SOURCE_CHOICES = [SOURCE_AUTO, SOURCE_TR, SOURCE_GR, SOURCE_NN, SOURCE_ING_CC, SOURCE_OPENBANK, SOURCE_SWQ]


def read_pdf_text_for_detection(pdf_path: Path) -> str:
    texts: list[str] = []
    try:
        reader = PdfReader(str(pdf_path))
        for page in reader.pages[:2]:
            texts.append(page.extract_text() or "")
    except Exception:
        pass

    if not "\n".join(texts).strip():
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages[:2]:
                    texts.append(page.extract_text() or "")
        except Exception:
            pass

    return "\n".join(texts)


def detect_source(pdf_path: Path) -> str:
    text = read_pdf_text_for_detection(pdf_path).upper()
    if "SWISSQUOTE BANK LTD" in text and "TRANSACTION STATEMENT" in text:
        return SOURCE_SWQ
    if "OPEN BETAALREKENING" in text or "OPEN BANK S.A." in text:
        return SOURCE_OPENBANK
    if "AFSCHRIFT CREDITCARD" in text and ("ING.NL" in text or "ING BANK" in text):
        return SOURCE_ING_CC
    if "GOLDREPUBLIC" in text:
        return SOURCE_GR
    if "TRADE REPUBLIC" in text or "TRBK" in text:
        return SOURCE_TR
    if "NATIONALE-NEDERLANDEN" in text or "NATIONALE NEDERLANDEN" in text or "NN BANK" in text or "NN.NL" in text:
        return SOURCE_NN
    raise StatementParseError(
        "Bron kon niet worden herkend als Trade Republic, GoldRepublic, Nationale-Nederlanden, ING Creditcard, OpenBank of Swissquote."
    )


def validate_source_selection(pdf_path: Path, selected_source: str) -> str:
    detected_source = detect_source(pdf_path)
    if selected_source != SOURCE_AUTO and selected_source != detected_source:
        raise StatementParseError(
            f"De gekozen partij is {selected_source}, maar de PDF is herkend als {detected_source}. "
            "Kies de juiste partij of gebruik Auto."
        )
    return detected_source


def process_pdf(
    pdf_path: Path,
    output_dir: Path,
    source: str = SOURCE_AUTO,
    gr_account_key: str | None = None,
    gr_prefix: str | None = None,
) -> ProcessResult:
    source = validate_source_selection(pdf_path, source)

    if source == SOURCE_TR:
        return process_trade_republic_pdf(pdf_path, output_dir)

    if source == SOURCE_GR:
        return process_goldrepublic_pdf(pdf_path, output_dir, account_key=gr_account_key, prefix=gr_prefix)

    if source == SOURCE_NN:
        return process_nn_pdf(pdf_path, output_dir)

    if source == SOURCE_ING_CC:
        return process_ing_creditcard_pdf(pdf_path, output_dir)

    if source == SOURCE_OPENBANK:
        return process_openbank_pdf(pdf_path, output_dir)

    if source == SOURCE_SWQ:
        return process_swissquote_pdf(pdf_path, output_dir)

    raise StatementParseError(f"Onbekende bron: {source}")


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Financiële PDF naar import-CSV")
        self.root.geometry("980x560")
        self.root.minsize(860, 440)

        self.pdf_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.source_var = tk.StringVar(value=SOURCE_AUTO)
        self.status_var = tk.StringVar(value="Kies een PDF-bestand en een doelmap.")

        self._build_ui()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Bron").grid(row=0, column=0, sticky="w", pady=(0, 6))
        source_combo = ttk.Combobox(frame, textvariable=self.source_var, values=SOURCE_CHOICES, state="readonly", width=24)
        source_combo.grid(row=1, column=0, sticky="w", pady=(0, 12))

        ttk.Label(frame, text="PDF-bestand").grid(row=2, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(frame, textvariable=self.pdf_var, width=104).grid(row=3, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text="Bladeren...", command=self.browse_pdf).grid(row=3, column=1, sticky="ew")

        ttk.Label(frame, text="Doelmap voor CSV-bestanden").grid(row=4, column=0, sticky="w", pady=(16, 6))
        ttk.Entry(frame, textvariable=self.output_var, width=104).grid(row=5, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(frame, text="Bladeren...", command=self.browse_output).grid(row=5, column=1, sticky="ew")

        ttk.Button(frame, text="Verwerken", command=self.run, width=22).grid(row=6, column=0, sticky="w", pady=(20, 8))

        ttk.Label(frame, text="Status").grid(row=7, column=0, sticky="w", pady=(16, 6))
        status = tk.Text(frame, height=14, wrap="word")
        status.grid(row=8, column=0, columnspan=2, sticky="nsew")
        status.insert("1.0", self.status_var.get())
        status.configure(state="disabled")
        self.status_text = status

        frame.columnconfigure(0, weight=1)
        frame.columnconfigure(1, weight=0)
        frame.rowconfigure(8, weight=1)

    def set_status(self, text: str) -> None:
        self.status_var.set(text)
        self.status_text.configure(state="normal")
        self.status_text.delete("1.0", "end")
        self.status_text.insert("1.0", text)
        self.status_text.configure(state="disabled")

    def browse_pdf(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Kies PDF-bestand",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if file_path:
            self.pdf_var.set(file_path)
            if not self.output_var.get().strip():
                self.output_var.set(str(Path(file_path).parent))

    def browse_output(self) -> None:
        folder = filedialog.askdirectory(title="Kies doelmap voor CSV-bestanden")
        if folder:
            self.output_var.set(folder)

    def run(self) -> None:
        pdf_path_raw = self.pdf_var.get().strip()
        output_dir_raw = self.output_var.get().strip()
        source = self.source_var.get().strip() or SOURCE_AUTO

        if not pdf_path_raw:
            messagebox.showwarning("Ontbrekend PDF-bestand", "Kies eerst een PDF-bestand.")
            return
        if not output_dir_raw:
            messagebox.showwarning("Ontbrekende doelmap", "Kies eerst een doelmap.")
            return

        pdf_path = Path(pdf_path_raw)
        output_dir = Path(output_dir_raw)

        if not pdf_path.exists():
            messagebox.showerror("Bestand niet gevonden", f"PDF-bestand bestaat niet:\n{pdf_path}")
            return

        try:
            result = process_pdf(pdf_path, output_dir, source=source)
        except Exception as exc:
            messagebox.showerror("Verwerken mislukt", str(exc))
            self.set_status(f"Fout:\n{exc}")
            return

        status_text = result_to_text(result)
        self.set_status(status_text)
        messagebox.showinfo("Klaar", status_text)


def run_gui() -> None:
    root = tk.Tk()
    App(root)
    root.mainloop()


def run_cli() -> None:
    parser = argparse.ArgumentParser(
        description="Maak import-CSV's uit Trade Republic-, GoldRepublic-, Nationale-Nederlanden-, ING Creditcard-, OpenBank- of Swissquote-PDF's. Zonder PDF-argument start de UI."
    )
    parser.add_argument("pdf", nargs="?", help="Pad naar PDF-bestand. Laat leeg om de UI te starten.")
    parser.add_argument("--outdir", default="output", help="Doelmap voor CSV-bestanden. Standaard: output")
    parser.add_argument("--source", choices=SOURCE_CHOICES, default=SOURCE_AUTO, help="Bron. Standaard: Auto")
    parser.add_argument("--gr-account-key", default=None, help="Optioneel GoldRepublic accountnummer/account-key")
    parser.add_argument("--gr-prefix", default=None, help="Optionele GoldRepublic bestandsnaam-prefix")

    args = parser.parse_args()

    if not args.pdf:
        run_gui()
        return

    pdf_path = Path(args.pdf)
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF niet gevonden: {pdf_path}")

    result = process_pdf(
        pdf_path=pdf_path,
        output_dir=Path(args.outdir),
        source=args.source,
        gr_account_key=args.gr_account_key,
        gr_prefix=args.gr_prefix,
    )
    print(result_to_text(result))


if __name__ == "__main__":
    run_cli()
