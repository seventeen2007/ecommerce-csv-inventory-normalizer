#!/usr/bin/env python3
"""Normalize Shopify, WooCommerce and supplier product feeds. Python standard library only."""
from __future__ import annotations

import argparse
import html
import csv
import io
import json
import posixpath
import re
import sys
import unicodedata
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from xml.etree import ElementTree as ET

__version__ = "1.0.0"

ALIASES = {
    "sku": ["sku", "variant sku", "item sku", "product sku", "item code", "product code", "supplier sku", "sku code", "item number"],
    "title": ["title", "name", "product name", "product title", "item name", "item title"],
    "description": ["body html", "description", "product description", "long description", "details"],
    "price": ["variant price", "price", "unit price", "selling price", "retail price", "product price"],
    "regular_price": ["regular price"],
    "sale_price": ["sale price"],
    "compare_at_price": ["variant compare at price", "compare at price", "msrp", "rrp", "list price"],
    "currency": ["currency", "currency code", "price currency", "variant currency"],
    "stock": ["variant inventory qty", "stock", "quantity", "qty", "inventory", "stock quantity", "on hand", "available quantity", "inventory quantity"],
    "barcode": ["variant barcode", "barcode", "ean", "upc", "gtin"],
    "brand": ["vendor", "brand", "manufacturer", "brand name"],
    "category": ["type", "category", "categories", "product type", "product category"],
    "handle": ["handle", "url handle"],
    "image": ["image src", "image", "images", "image url", "product image"],
    "tags": ["tags", "product tags"],
    "option1_name": ["option1 name", "option 1 name"],
    "option1_value": ["option1 value", "option 1 value"],
    "woo_type": [],
}
CURRENCIES = set("USD EUR GBP AUD CAD NZD SGD IDR MYR JPY CNY HKD INR CHF SEK NOK DKK THB PHP AED SAR BRL MXN KRW ZAR".split())
ZERO_DECIMAL = {"IDR", "JPY", "KRW"}
SYMBOLS = [
    ("US$", "USD"), ("AU$", "AUD"), ("A$", "AUD"), ("SG$", "SGD"), ("S$", "SGD"),
    ("CA$", "CAD"), ("C$", "CAD"), ("NZ$", "NZD"), ("HK$", "HKD"),
    ("£", "GBP"), ("€", "EUR"), ("RP", "IDR"),
]
CANONICAL = [
    "sku", "handle", "title", "description", "brand", "category", "price",
    "compare_at_price", "currency", "stock", "barcode", "image", "tags",
    "option1_name", "option1_value",
]
SHOPIFY = {
    "handle": "Handle", "title": "Title", "description": "Body (HTML)",
    "brand": "Vendor", "category": "Type", "tags": "Tags",
}
WOO_PRODUCT_TYPES = {"simple", "variable", "variation", "grouped", "external"}


class FeedError(ValueError):
    """A whole-file or configuration error."""


class RowError(ValueError):
    def __init__(self, code: str, field: str, message: str):
        super().__init__(message)
        self.code = code
        self.field = field


def header_key(value: str) -> str:
    value = unicodedata.normalize("NFKC", value).casefold()
    return " ".join(re.sub(r"[^\w]+", " ", value.replace("_", " ")).split())


def clean(value: object) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value)).replace("\ufeff", "")
    text = text.replace("\u200b", "").replace("\u200c", "").replace("\u200d", "")
    return " ".join(text.split())


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def xml(archive: zipfile.ZipFile, name: str) -> ET.Element:
    try:
        data = archive.read(name)
    except KeyError as exc:
        raise FeedError(f"Excel workbook is missing {name}") from exc
    if b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
        raise FeedError("Excel XML containing document types or entities is not supported")
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise FeedError(f"Invalid Excel XML in {name}: {exc}") from exc


def read_xlsx(path: Path, sheet: str | None = None) -> list[list[str]]:
    try:
        archive = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile) as exc:
        raise FeedError(f"Cannot open Excel workbook {path}: {exc}") from exc
    with archive:
        if sum(i.file_size for i in archive.infolist()) > 200 * 1024 * 1024:
            raise FeedError("Excel workbook exceeds the 200 MB uncompressed size limit")
        workbook = xml(archive, "xl/workbook.xml")
        sheets = [e for e in workbook.iter() if local(e.tag) == "sheet"]
        if not sheets:
            raise FeedError("Excel workbook contains no worksheets")
        if sheet is None:
            chosen = sheets[0]
        else:
            matches = [s for s in sheets if s.attrib.get("name") == sheet]
            if not matches:
                names = ", ".join(s.attrib.get("name", "") for s in sheets)
                raise FeedError(f"Worksheet {sheet!r} not found. Available worksheets: {names}")
            chosen = matches[0]
        rel_id = next((v for k, v in chosen.attrib.items() if local(k) == "id"), None)
        rels = xml(archive, "xl/_rels/workbook.xml.rels")
        target = next((r.attrib.get("Target") for r in rels if r.attrib.get("Id") == rel_id), None)
        if not target:
            raise FeedError("Cannot locate the selected Excel worksheet")
        target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))

        def rich_text(element: ET.Element) -> str:
            parts = []
            for child in element:
                kind = local(child.tag)
                if kind == "t":
                    parts.append(child.text or "")
                elif kind == "r":
                    parts.extend(t.text or "" for t in child if local(t.tag) == "t")
            return "".join(parts)

        shared: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            shared = [rich_text(e) for e in xml(archive, "xl/sharedStrings.xml") if local(e.tag) == "si"]

        rows: list[list[str]] = []
        root = xml(archive, target)
        for row in root.iter():
            if local(row.tag) != "row":
                continue
            row_number = int(row.attrib.get("r", len(rows) + 1))
            if row_number > 1_000_000:
                raise FeedError("Excel worksheet contains too many rows")
            while len(rows) < row_number - 1:
                rows.append([])
            values: list[str] = []
            for cell in row:
                if local(cell.tag) != "c":
                    continue
                ref = cell.attrib.get("r", "")
                letters = re.match(r"[A-Z]+", ref)
                if letters:
                    col = 0
                    for ch in letters.group():
                        col = col * 26 + ord(ch) - 64
                    col -= 1
                else:
                    col = len(values)
                if col > 16383:
                    raise FeedError("Excel cell column is out of range")
                while len(values) <= col:
                    values.append("")
                kind = cell.attrib.get("t", "n")
                v = next((c.text or "" for c in cell if local(c.tag) == "v"), "")
                formula = next((c for c in cell if local(c.tag) == "f"), None)
                if formula is not None and v == "":
                    raise FeedError(f"Excel formula in {ref} has no cached value; recalculate and save the workbook")
                if kind == "s":
                    try:
                        v = shared[int(v)]
                    except (ValueError, IndexError) as exc:
                        raise FeedError(f"Invalid shared string in Excel cell {ref}") from exc
                elif kind == "inlineStr":
                    inline = next((c for c in cell if local(c.tag) == "is"), None)
                    v = rich_text(inline) if inline is not None else ""
                elif kind == "e":
                    raise FeedError(f"Excel error {v} in cell {ref}")
                elif kind == "b":
                    v = "TRUE" if v == "1" else "FALSE"
                values[col] = v
            if len(rows) < row_number:
                rows.append(values)
            else:
                rows[row_number - 1] = values
        return rows


@dataclass
class SourceRow:
    source: str
    row: int
    data: dict[str, str]
    handle: str = ""
    image_only: bool = False
    malformed: bool = False
    platform: str = "supplier"


def issue(source: str, row: int, sku: str, severity: str, code: str,
          field: str, original: object, result: object, message: str) -> dict:
    return {
        "source": source, "row": row, "sku": sku, "severity": severity,
        "code": code, "field": field, "original": str(original),
        "result": str(result), "message": message,
    }


def read_table(path: Path, sheet: str | None = None, encoding: str = "utf-8-sig") -> list[list[str]]:
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        return read_xlsx(path, sheet)
    if sheet is not None:
        raise FeedError("--sheet can only be used with Excel .xlsx inputs")
    if suffix not in (".csv", ".tsv"):
        raise FeedError(f"Unsupported input format: {path}. Use .csv, .tsv or .xlsx")
    try:
        text = path.read_text(encoding=encoding)
    except (OSError, UnicodeError, LookupError) as exc:
        raise FeedError(f"Cannot read {path}: {exc}. Use --encoding for non-UTF-8 CSV files.") from exc
    if not text.strip():
        raise FeedError(f"Input file is empty: {path}")
    delimiter = "\t" if suffix == ".tsv" else ","
    if suffix == ".csv":
        # Detect from the first non-empty logical line by trying supported delimiters.
        candidates = []
        for candidate in [",", ";", "\t", "|"]:
            try:
                reader = csv.reader(io.StringIO(text, newline=""), delimiter=candidate, strict=True)
                first = next((r for r in reader if any(c.strip() for c in r)), [])
            except csv.Error:
                continue
            recognized = 0
            known = {a for aliases in ALIASES.values() for a in aliases}
            for cell in first:
                if header_key(cell) in known:
                    recognized += 1
            candidates.append((recognized, len(first), candidate))
        if candidates:
            delimiter = max(candidates, key=lambda c: (c[0], c[1]))[2]
    try:
        reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True)
        table = []
        previous = 0
        for row in reader:
            # Preserve the starting physical line number for multiline CSV records.
            while len(table) < previous:
                table.append([])
            table.append(row)
            previous = reader.line_num
        return table
    except csv.Error as exc:
        raise FeedError(f"Malformed CSV in {path}: {exc}") from exc


def load_feed(path: Path, mapping: dict[str, str] | None = None,
              sheet: str | None = None, encoding: str = "utf-8-sig") -> tuple[list[SourceRow], list[dict]]:
    # CSV-only files should not fail merely because another input uses --sheet.
    table = read_table(path, sheet if path.suffix.lower() == ".xlsx" else None, encoding)
    header_index = next((i for i, r in enumerate(table) if any(clean(c) for c in r)), None)
    if header_index is None:
        raise FeedError(f"Input file is empty: {path}")
    headers = [clean(h) for h in table[header_index]]
    keys = [header_key(h) for h in headers]
    source = str(path)
    issues: list[dict] = []

    is_woo = "regular price" in keys
    is_shopify = (
        ("handle" in keys or "url handle" in keys)
        and ("variant sku" in keys or "variant price" in keys)
    )
    platform = "shopify" if is_shopify else "woocommerce" if is_woo else "supplier"
    lookup: dict[str, str] = {}
    for field, aliases in ALIASES.items():
        for alias in [header_key(field), *aliases]:
            lookup.setdefault(alias, field)
    custom = {header_key(k): v for k, v in (mapping or {}).items()}
    columns: dict[str, list[int]] = defaultdict(list)
    for i, key in enumerate(keys):
        if key in custom:
            field = custom[key]
            if field and field != "ignore":
                columns[field].append(i)
        elif is_woo and key == "type":
            columns["woo_type"].append(i)
        elif key in lookup:
            columns[lookup[key]].append(i)
        elif key:
            issues.append(issue(source, header_index + 1, "", "info", "ignored_column", headers[i], headers[i], "", "Column is not mapped and was ignored"))

    missing = []
    if "sku" not in columns:
        missing.append("sku")
    if "title" not in columns:
        missing.append("title")
    if not ({"price", "regular_price", "sale_price"} & columns.keys()):
        missing.append("price")
    if missing:
        raise FeedError(f"{path}: missing required columns: {', '.join(missing)}. Use --mapping for custom headers.")

    rows = []
    groups: dict[str, dict[str, str]] = {}
    for index in range(header_index + 1, len(table)):
        raw = table[index]
        if not any(clean(c) for c in raw):
            continue
        number = index + 1
        malformed = len(raw) > len(headers) and any(clean(c) for c in raw[len(headers):])
        data: dict[str, str] = {}
        for field, positions in columns.items():
            values = [clean(raw[p]) if p < len(raw) else "" for p in positions]
            present = [v for v in values if v]
            data[field] = present[0] if present else ""
            if len(set(present)) > 1:
                issues.append(issue(source, number, data.get("sku", ""), "warning", "column_conflict", field,
                                    " | ".join(values), data[field], "Multiple mapped columns disagree; the leftmost non-empty value was used"))
        handle = data.get("handle", "")
        image_only = False
        if is_shopify and handle:
            if handle in groups:
                if not data.get("sku") and not data.get("price") and not data.get("title") and not data.get("option1_value"):
                    image_only = True
                else:
                    for field in ("title", "description", "brand", "category", "tags", "image", "option1_name"):
                        if not data.get(field) and groups[handle].get(field):
                            data[field] = groups[handle][field]
            else:
                groups[handle] = dict(data)
            for field, value in data.items():
                if value and not groups[handle].get(field):
                    groups[handle][field] = value
        if image_only:
            issues.append(issue(source, number, "", "info", "additional_image_skipped", "image",
                                data.get("image", ""), "", "Additional Shopify image-only row; only the primary product image is exported"))
            continue
        rows.append(SourceRow(source, number, data, handle, image_only, malformed, platform))
    return rows, issues


def normalize_sku(value: str) -> str:
    value = clean(value).upper()
    value = re.sub(r"[\s_]+", "-", value)
    value = re.sub(r"-+", "-", value).strip("-")
    if not value:
        raise RowError("missing_sku", "sku", "SKU is required")
    if not re.fullmatch(r"[A-Z0-9][A-Z0-9.\-]*", value):
        raise RowError("invalid_sku", "sku", "SKU may contain only letters A-Z, digits, dots and hyphens after normalization")
    return value


def slugify(value: str) -> str:
    value = unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"[^a-z0-9]+", "-", value).strip("-")


def validate_currency(value: str) -> str:
    value = clean(value).upper()
    if value not in CURRENCIES:
        raise FeedError(f"Unsupported currency code: {value!r}")
    return value


def parse_price(value: str, row_currency: str = "", default_currency: str | None = None,
                locale: str = "auto", field: str = "price") -> tuple[Decimal, str, list[str]]:
    text = clean(value).upper()
    warnings: list[str] = []
    if not text:
        raise RowError("missing_price", field, "Price is required")
    if text.startswith("-") or text.endswith("-") or (text.startswith("(") and text.endswith(")")):
        raise RowError("negative_price", field, "Negative prices are not supported")

    found: list[str] = []
    if row_currency:
        currency = clean(row_currency).upper()
        if currency not in CURRENCIES:
            raise RowError("invalid_currency", "currency", f"Unsupported currency code: {row_currency!r}")
        found.append(currency)
    if not re.search(r"\d", text):
        raise RowError("invalid_price", field, f"Cannot parse price {value!r}")
    codes = re.findall(r"(?<![A-Z])[A-Z]{3}(?![A-Z])", text)
    for code in codes:
        if code not in CURRENCIES:
            raise RowError("invalid_currency", field, f"Unsupported currency code in price: {code}")
        found.append(code)
    text = re.sub(r"(?<![A-Z])[A-Z]{3}(?![A-Z])", "", text).strip()

    symbol_count = 0
    for symbol, currency in SYMBOLS:
        if symbol in text:
            matches = text.count(symbol)
            # Rp must be a prefix or suffix, not part of arbitrary text.
            found.append(currency)
            text = text.replace(symbol, "")
            symbol_count += matches
    if "$" in text:
        symbol_count += text.count("$")
        text = text.replace("$", "")
        explicit = set(found)
        if len(explicit) == 1 and next(iter(explicit)) in {"USD", "AUD", "CAD", "NZD", "SGD", "HKD", "MXN"}:
            pass
        elif default_currency in {"USD", "AUD", "CAD", "NZD", "SGD", "HKD", "MXN"}:
            found.append(default_currency)
        else:
            found.append("USD")
            warnings.append("ambiguous_currency")
    if symbol_count > 1:
        raise RowError("invalid_price", field, f"Multiple currency symbols in {value!r}")
    if len(set(found)) > 1:
        raise RowError("currency_conflict", "currency", f"Conflicting currencies: {', '.join(sorted(set(found)))}")
    currency = found[0] if found else default_currency
    if not currency:
        raise RowError("missing_currency", "currency", "No currency found; provide --default-currency")

    number = text.strip()
    # Accept space or apostrophe as a thousands separator only in valid groups.
    if re.fullmatch(r"\d{1,3}(?:[ '\u202f]\d{3})+(?:[.,]\d+)?", number):
        number = re.sub(r"[ '\u202f]", "", number)
    if not re.fullmatch(r"\d[\d,.]*", number):
        raise RowError("invalid_price", field, f"Cannot parse price {value!r}")

    decimal_sep = ""
    group_sep = ""
    if locale == "us":
        decimal_sep, group_sep = ".", ","
    elif locale == "eu":
        decimal_sep, group_sep = ",", "."
    elif "," in number and "." in number:
        decimal_sep = "," if number.rfind(",") > number.rfind(".") else "."
        group_sep = "." if decimal_sep == "," else ","
    elif "," in number or "." in number:
        sep = "," if "," in number else "."
        parts = number.split(sep)
        if len(parts) > 2:
            group_sep = sep
        elif len(parts[-1]) == 3 and 1 <= len(parts[0]) <= 3 and parts[0] != "0":
            # A single dot is conventionally decimal; a single comma can be either.
            warnings.append("ambiguous_separator")
            if sep == ",":
                group_sep = sep
            else:
                decimal_sep = sep
        else:
            decimal_sep = sep

    if decimal_sep:
        if number.count(decimal_sep) > 1:
            raise RowError("invalid_price", field, f"Invalid decimal separators in {value!r}")
        integer, _, fraction = number.partition(decimal_sep)
        if decimal_sep in number and not fraction:
            raise RowError("invalid_price", field, f"Missing decimal digits in {value!r}")
    else:
        integer, fraction = number, ""

    if group_sep and group_sep in integer:
        if not re.fullmatch(rf"\d{{1,3}}(?:{re.escape(group_sep)}\d{{3}})+", integer):
            raise RowError("invalid_price", field, f"Invalid thousands grouping in {value!r}")
        integer = integer.replace(group_sep, "")
    if not integer.isdigit() or (fraction and not fraction.isdigit()):
        raise RowError("invalid_price", field, f"Cannot parse price {value!r}")
    try:
        amount = Decimal(integer + ("." + fraction if fraction else ""))
    except InvalidOperation as exc:
        raise RowError("invalid_price", field, f"Cannot parse price {value!r}") from exc
    if not amount.is_finite() or amount >= Decimal("1000000000000"):
        raise RowError("invalid_price", field, "Price is too large or not finite")
    return amount, currency, warnings


def money(amount: Decimal, currency: str) -> str:
    quantum = Decimal("1") if currency in ZERO_DECIMAL else Decimal("0.01")
    return format(amount.quantize(quantum, rounding=ROUND_HALF_UP), "f")


def parse_stock(value: str) -> str:
    if not value:
        return ""
    text = clean(value)
    if re.fullmatch(r"\d{1,3}(?:,\d{3})+", text):
        text = text.replace(",", "")
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    if not re.fullmatch(r"\d+", text):
        raise RowError("invalid_stock", "stock", f"Stock must be a non-negative whole number, got {value!r}")
    return str(int(text))


def load_json_object(path: Path) -> dict:
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise FeedError(f"Cannot read JSON {path}: {exc}") from exc
    if not isinstance(data, dict):
        raise FeedError(f"{path} must contain a JSON object")
    return data


@dataclass
class Options:
    default_currency: str | None = None
    locale: str = "auto"
    target_currency: str | None = None
    rates: dict[str, Decimal] | None = None
    duplicates: str = "first"


def normalize_row(row: SourceRow, options: Options, issues: list[dict]) -> dict[str, str]:
    d = row.data
    sku = ""

    def report(severity, code, field, original, result, message):
        issues.append(issue(row.source, row.row, sku, severity, code, field, original, result, message))

    if row.malformed:
        raise RowError("malformed_row", "", "Row contains more values than the header")
    sku = normalize_sku(d.get("sku", ""))
    if sku != d.get("sku", ""):
        report("info", "sku_normalized", "sku", d.get("sku", ""), sku, "SKU formatting was normalized")
    title = clean(d.get("title", ""))
    if not title:
        raise RowError("missing_title", "title", "Product title is required")

    if row.platform == "woocommerce":
        kind = d.get("woo_type", "").lower()
        if kind == "variable":
            raise RowError("woo_parent_skipped", "type", "WooCommerce variable parent has no standalone selling price; import its variations separately")

    currency_value = d.get("currency", "")

    def price(field: str, optional: bool = False):
        value = d.get(field, "")
        if optional and not value:
            return None
        amount, currency, warnings = parse_price(value, currency_value, options.default_currency, options.locale, field)
        for warning in warnings:
            if warning == "ambiguous_currency":
                report("warning", warning, field, value, currency, "Ambiguous dollar symbol interpreted as USD; specify --default-currency")
            else:
                report("warning", warning, field, value, str(amount),
                       f"Ambiguous separator interpreted automatically as {amount}; use --locale us or eu to control parsing")
        return amount, currency

    compare = None
    if d.get("price"):
        selling = price("price")
    elif d.get("sale_price"):
        selling = price("sale_price")
        compare = price("regular_price", optional=True)
    elif d.get("regular_price"):
        selling = price("regular_price")
    else:
        selling = price("price")
    assert selling is not None
    amount, currency = selling
    explicit_compare = price("compare_at_price", optional=True)
    if explicit_compare is not None:
        compare = explicit_compare
    compare_amount = None
    if compare is not None:
        compare_amount, compare_currency = compare
        if compare_currency != currency:
            raise RowError("currency_conflict", "compare_at_price", "Selling and comparison prices use different currencies")
        if compare_amount < amount:
            raise RowError("invalid_compare_price", "compare_at_price", "Comparison price is lower than the selling price")
        if compare_amount == amount:
            report("warning", "redundant_compare_price", "compare_at_price", compare_amount, "", "Comparison price equals selling price and was removed")
            compare_amount = None

    original_currency = currency
    original_amount = amount
    if options.target_currency and currency != options.target_currency:
        rates = options.rates or {}
        if currency not in rates:
            raise RowError("missing_exchange_rate", "currency", f"No exchange rate from {currency} to {options.target_currency}")
        amount *= rates[currency]
        if compare_amount is not None:
            compare_amount *= rates[currency]
        currency = options.target_currency

    if amount >= Decimal("1000000000000") or (compare_amount is not None and compare_amount >= Decimal("1000000000000")):
        raise RowError("invalid_price", "price", "Converted price is too large")
    formatted = money(amount, currency)
    formatted_compare = money(compare_amount, currency) if compare_amount is not None else ""
    if formatted_compare and Decimal(formatted_compare) <= Decimal(formatted):
        if compare_amount is not None and formatted_compare == formatted:
            report("warning", "rounded_compare_price", "compare_at_price", formatted_compare, "", "Comparison price equals selling price after rounding and was removed")
        formatted_compare = ""
    if currency != original_currency:
        report("info", "currency_converted", "currency", f"{original_amount} {original_currency}",
               f"{formatted} {currency}", "Converted using the supplied exchange rate")
    elif amount != Decimal(formatted):
        report("info", "price_rounded", "price", amount, formatted, "Price rounded to the currency's minor units")
    if amount == 0:
        report("warning", "zero_price", "price", amount, formatted, "Product has a zero price")

    stock = parse_stock(d.get("stock", ""))
    if not stock:
        report("warning", "missing_stock", "stock", "", "", "Stock is missing and remains blank")
    barcode = clean(d.get("barcode", ""))
    if barcode and not re.fullmatch(r"\d+", barcode):
        report("warning", "invalid_barcode", "barcode", barcode, barcode, "Barcode is not entirely numeric; preserved for review")

    image = d.get("image", "").split(",")[0].strip()
    if image and not re.match(r"^https?://[^\s/]+", image, re.I):
        report("warning", "invalid_image", "image", image, "", "Image URL is not an absolute HTTP(S) URL and was removed")
        image = ""
    handle = slugify(d.get("handle", "")) or slugify(title) or slugify(sku) or "product"
    tags = []
    for tag in d.get("tags", "").split(","):
        tag = clean(tag)
        if tag and tag.casefold() not in {t.casefold() for t in tags}:
            tags.append(tag)

    return {
        "sku": sku, "handle": handle, "title": title,
        "description": clean(html.unescape(re.sub(r"<[^>]+>", " ", d.get("description", "")))),
        "brand": d.get("brand", ""), "category": d.get("category", ""),
        "price": formatted, "compare_at_price": formatted_compare, "currency": currency,
        "stock": stock, "barcode": barcode, "image": image, "tags": ", ".join(tags),
        "option1_name": d.get("option1_name", ""), "option1_value": d.get("option1_value", ""),
    }


def duplicate_differences(a: tuple[SourceRow, dict[str, str]], b: tuple[SourceRow, dict[str, str]]) -> list[str]:
    differences = [k for k in CANONICAL if a[1][k] != b[1][k]]
    if "handle" in differences and (not a[0].data.get("handle") or not b[0].data.get("handle")):
        differences.remove("handle")
    return differences


def normalize_feeds(rows: list[SourceRow], options: Options, initial_issues: list[dict] | None = None):
    issues = list(initial_issues or [])
    groups: dict[str, list[tuple[SourceRow, dict[str, str]]]] = defaultdict(list)
    invalid = 0
    quarantined = 0
    duplicate_count = 0
    for row in rows:
        local_issues: list[dict] = []
        try:
            product = normalize_row(row, options, local_issues)
            issues.extend(local_issues)
            groups[product["sku"]].append((row, product))
        except RowError as exc:
            invalid += 1
            severity = "info" if exc.code == "woo_parent_skipped" else "error"
            issues.append(issue(row.source, row.row, row.data.get("sku", ""), severity, exc.code,
                                exc.field, row.data.get(exc.field, ""), "", str(exc)))

    kept: list[tuple[SourceRow, dict]] = []
    for sku, entries in groups.items():
        if len(entries) == 1:
            kept.append(entries[0])
            continue
        duplicate_count += len(entries) - 1
        identical = all(not duplicate_differences(entries[0], entry) for entry in entries[1:])
        if not identical and options.duplicates == "reject":
            quarantined += len(entries)
            for row, product in entries:
                issues.append(issue(row.source, row.row, sku, "error", "duplicate_quarantined", "sku",
                                    row.data.get("sku", ""), "", "Conflicting duplicate SKU quarantined"))
            continue
        winner = entries[-1] if options.duplicates == "last" else entries[0]
        kept.append(winner)
        for row, product in entries:
            if row is winner[0]:
                continue
            differences = duplicate_differences(winner, (row, product))
            reference = f"{winner[0].source}:{winner[0].row}"
            if not differences:
                issues.append(issue(row.source, row.row, sku, "info", "duplicate_identical", "sku",
                                    row.data.get("sku", ""), reference, "Identical duplicate removed; retained row is shown in result"))
            else:
                for field in differences:
                    issues.append(issue(row.source, row.row, sku, "warning", "duplicate_conflict", field,
                                        product[field], winner[1][field],
                                        f"Conflicting duplicate; result shows the value retained from {reference}"))

    kept.sort(key=lambda item: rows.index(item[0]))
    products = [p for _, p in kept]

    # Unrelated products must not accidentally become Shopify variants.
    handle_sources: dict[str, SourceRow] = {}
    used_handles = {p["handle"] for p in products}
    for row, product in kept:
        handle = product["handle"]
        if handle not in handle_sources:
            handle_sources[handle] = row
            continue
        first = handle_sources[handle]
        same_group = row.platform == "shopify" and row.handle and row.source == first.source and row.handle == first.handle
        if not same_group:
            base = slugify(f"{handle}-{product['sku']}") or "product"
            candidate = base
            n = 2
            while candidate in used_handles:
                candidate = f"{base}-{n}"
                n += 1
            product["handle"] = candidate
            used_handles.add(candidate)
            handle_sources[candidate] = row
            issues.append(issue(row.source, row.row, product["sku"], "warning", "handle_conflict", "handle",
                                handle, candidate, "Unrelated products shared a handle; a unique handle was assigned"))
    return products, issues, {
        "input_rows": len(rows),
        "exported_products": len(products),
        "invalid_or_skipped_rows": invalid,
        "duplicate_rows": duplicate_count,
        "quarantined_rows": quarantined,
    }


def compare_baseline(products: list[dict], baseline: list[dict], issues: list[dict], source: str,
                     fields: set[str] | None = None) -> None:
    old = {p["sku"]: p for p in baseline}
    new = {p["sku"]: p for p in products}
    for sku, product in new.items():
        if sku not in old:
            issues.append(issue(source, 0, sku, "info", "baseline_new", "sku", "", sku, "Product is not present in the baseline"))
            continue
        for field in CANONICAL:
            if field == "sku" or (fields is not None and field not in fields):
                continue
            if old[sku][field] != product[field]:
                issues.append(issue(source, 0, sku, "warning", "baseline_changed", field,
                                    old[sku][field], product[field], "Value differs from the baseline catalog"))
    for sku in old.keys() - new.keys():
        issues.append(issue(source, 0, sku, "warning", "baseline_missing", "sku", sku, "",
                            "Baseline product is absent from the new valid catalog"))


def export_products(products: list[dict], target: str) -> tuple[list[str], list[dict]]:
    if target == "canonical":
        return CANONICAL, products
    if target == "shopify":
        headers = [
            "Handle", "Title", "Body (HTML)", "Vendor", "Type", "Tags", "Published",
            "Option1 Name", "Option1 Value", "Variant SKU", "Variant Inventory Tracker",
            "Variant Inventory Qty", "Variant Inventory Policy", "Variant Fulfillment Service",
            "Variant Price", "Variant Compare At Price", "Variant Barcode", "Image Src", "Status",
        ]
        output = []
        seen = set()
        for p in products:
            first = p["handle"] not in seen
            seen.add(p["handle"])
            output.append({
                "Handle": p["handle"],
                "Title": p["title"] if first else "",
                "Body (HTML)": p["description"] if first else "",
                "Vendor": p["brand"] if first else "",
                "Type": p["category"] if first else "",
                "Tags": p["tags"] if first else "",
                "Published": "FALSE" if first else "",
                "Option1 Name": (p["option1_name"] or "Title") if first else "",
                "Option1 Value": p["option1_value"] or "Default Title",
                "Variant SKU": p["sku"],
                "Variant Inventory Tracker": "shopify" if p["stock"] != "" else "",
                "Variant Inventory Qty": p["stock"],
                "Variant Inventory Policy": "deny",
                "Variant Fulfillment Service": "manual",
                "Variant Price": p["price"],
                "Variant Compare At Price": p["compare_at_price"],
                "Variant Barcode": p["barcode"],
                "Image Src": p["image"] if first else "",
                "Status": "draft" if first else "",
            })
        return headers, output
    if target == "woocommerce":
        headers = ["Type", "SKU", "Name", "Published", "Description", "Regular price",
                   "Sale price", "Categories", "Tags", "Images", "Stock", "In stock?"]
        output = []
        for p in products:
            discounted = bool(p["compare_at_price"])
            output.append({
                "Type": "simple", "SKU": p["sku"], "Name": p["title"], "Published": "0",
                "Description": p["description"],
                "Regular price": p["compare_at_price"] if discounted else p["price"],
                "Sale price": p["price"] if discounted else "",
                "Categories": p["category"], "Tags": p["tags"], "Images": p["image"],
                "Stock": p["stock"],
                "In stock?": "" if p["stock"] == "" else ("1" if int(p["stock"]) > 0 else "0"),
            })
        return headers, output
    raise FeedError(f"Unsupported export target: {target}")


def spreadsheet_safe(value: object) -> object:
    if isinstance(value, str) and (
        value.lstrip().startswith(("=", "+", "-", "@")) or value.startswith(("\t", "\r", "\n"))
    ):
        return "'" + value
    return value


def csv_text(headers: list[str], rows: list[dict], protect: bool = True) -> str:
    buffer = io.StringIO(newline="")
    writer = csv.DictWriter(buffer, fieldnames=headers, lineterminator="\n")
    writer.writeheader()
    for row in rows:
        writer.writerow({k: spreadsheet_safe(row.get(k, "")) if protect else row.get(k, "") for k in headers})
    return buffer.getvalue()


def parse_rates(path: Path) -> tuple[str, dict[str, Decimal]]:
    data = load_json_object(path)
    if "target" not in data or not isinstance(data.get("rates"), dict):
        raise FeedError("Rates file must contain 'target' and a 'rates' object")
    target = validate_currency(str(data["target"]))
    rates = {}
    for key, value in data["rates"].items():
        currency = validate_currency(key)
        try:
            if isinstance(value, bool):
                raise InvalidOperation
            rate = Decimal(str(value))
        except InvalidOperation as exc:
            raise FeedError(f"Invalid exchange rate for {currency}") from exc
        if not rate.is_finite() or rate <= 0 or rate > Decimal("1000000000"):
            raise FeedError(f"Exchange rate for {currency} must be positive and finite")
        rates[currency] = rate
    return target, rates


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Clean, deduplicate and validate e-commerce product feeds.")
    parser.add_argument("inputs", nargs="+", type=Path, help="One or more CSV, TSV or XLSX feeds")
    parser.add_argument("-o", "--output", type=Path, default=Path("output"), help="Output directory")
    parser.add_argument("--target", choices=["canonical", "shopify", "woocommerce"], default="canonical")
    parser.add_argument("--default-currency", help="ISO currency used when a row does not specify one")
    parser.add_argument("--locale", choices=["auto", "us", "eu"], default="auto", help="Price number format")
    parser.add_argument("--rates", type=Path, help="JSON file with target currency and conversion multipliers")
    parser.add_argument("--duplicates", choices=["first", "last", "reject"], default="first")
    parser.add_argument("--mapping", type=Path, help="JSON object mapping source headers to canonical fields")
    parser.add_argument("--sheet", help="Excel worksheet name; defaults to the first worksheet")
    parser.add_argument("--encoding", default="utf-8-sig", help="CSV text encoding, for example cp1252")
    parser.add_argument("--baseline", type=Path, help="Previous catalog to compare against the cleaned feed")
    parser.add_argument("--strict", action="store_true", help="Write outputs, then exit with status 1 if any errors occurred")
    parser.add_argument("--force", action="store_true", help="Replace existing generated files")
    parser.add_argument("--allow-formulas", action="store_true", help="Disable spreadsheet formula protection in product export only")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args(argv)
    try:
        default = validate_currency(args.default_currency) if args.default_currency else None
        target_currency, rates = parse_rates(args.rates) if args.rates else (None, None)
        mapping = load_json_object(args.mapping) if args.mapping else {}
        allowed = set(ALIASES) - {"woo_type"} | {"ignore"}
        for key, value in mapping.items():
            if not isinstance(value, str) or value not in allowed:
                raise FeedError(f"Invalid mapping for {key!r}: {value!r}. Allowed fields: {', '.join(sorted(allowed))}")
        options = Options(default, args.locale, target_currency, rates, args.duplicates)
        rows: list[SourceRow] = []
        initial: list[dict] = []
        for path in args.inputs:
            loaded, found = load_feed(path, mapping, args.sheet, args.encoding)
            rows.extend(loaded)
            initial.extend(found)
        products, issues, summary = normalize_feeds(rows, options, initial)
        if args.baseline:
            base_rows, _ = load_feed(args.baseline, mapping, args.sheet, args.encoding)
            base_products, base_issues, _ = normalize_feeds(base_rows, options)
            base_errors = [i for i in base_issues if i["severity"] == "error"]
            if base_errors:
                raise FeedError(f"Baseline contains {len(base_errors)} invalid or conflicting record errors; clean it first")
            fields = set().union(*(set(r.data) for r in base_rows)) if base_rows else set()
            if fields & {"price", "regular_price", "sale_price"}:
                fields.update({"price", "currency"})
            if fields & {"sale_price", "regular_price"}:
                fields.add("compare_at_price")
            compare_baseline(products, base_products, issues, str(args.baseline), fields)

        currencies = sorted({p["currency"] for p in products})
        if args.target != "canonical" and len(currencies) > 1:
            issues.append(issue("", 0, "", "warning", "mixed_currencies", "currency", ", ".join(currencies), "",
                                "Platform imports use the store currency; convert to one currency with --rates before importing"))
        headers, exported = export_products(products, args.target)
        if not args.allow_formulas:
            for index, product in enumerate(exported):
                for field, value in product.items():
                    if spreadsheet_safe(value) != value:
                        sku = exported[index].get("sku", exported[index].get("SKU", exported[index].get("Variant SKU", "")))
                        issues.append(issue("", 0, str(sku), "warning", "formula_escaped", field, value,
                                            spreadsheet_safe(value), "Prefixed an apostrophe to prevent spreadsheet formula execution"))
        summary["currencies"] = currencies
        summary["issues_by_severity"] = dict(sorted(Counter(i["severity"] for i in issues).items()))
        report_fields = ["source", "row", "sku", "severity", "code", "field", "original", "result", "message"]
        files = {
            args.output / "products.csv": csv_text(headers, exported, not args.allow_formulas),
            args.output / "discrepancies.csv": csv_text(report_fields, issues),
            args.output / "report.json": json.dumps({"version": __version__, "target": args.target,
                                                    "summary": summary, "issues": issues},
                                                   indent=2, ensure_ascii=False) + "\n",
        }
        protected = [*args.inputs, *[p for p in (args.rates, args.mapping, args.baseline) if p]]
        resolved = {p.resolve() for p in protected}
        for path in files:
            if path.resolve() in resolved:
                raise FeedError(f"Refusing to overwrite an input file: {path}")
            if path.is_symlink():
                raise FeedError(f"Refusing to write through a symbolic link: {path}")
            if path.exists():
                if not args.force:
                    raise FeedError(f"Output already exists: {path}. Use --force to replace it.")
                if not path.is_file():
                    raise FeedError(f"Output path is not a file: {path}")
        args.output.mkdir(parents=True, exist_ok=True)
        for path, content in files.items():
            path.write_text(content, encoding="utf-8", newline="")
    except (FeedError, OSError, ValueError, zipfile.BadZipFile) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    print(f"Exported {summary['exported_products']} of {summary['input_rows']} product rows to {args.output}")
    print(f"Discrepancy report: {args.output / 'discrepancies.csv'}")
    if args.strict and any(i["severity"] == "error" for i in issues):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
