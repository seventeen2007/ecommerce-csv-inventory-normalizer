import contextlib
import csv
import io
import json
import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import normalize as n


class InventoryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.addCleanup(self.tmp.cleanup)

    def feed(self, content, name="feed.csv"):
        path = self.dir / name
        path.write_text(content, encoding="utf-8")
        return path

    def process(self, content, **kwargs):
        rows, initial = n.load_feed(self.feed(content))
        options = n.Options(default_currency="USD", **kwargs)
        return n.normalize_feeds(rows, options, initial)

    def cli(self, *args):
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            return n.main([str(a) for a in args])

    def csv(self, path):
        with Path(path).open(encoding="utf-8", newline="") as f:
            return list(csv.DictReader(f))

    def test_sku_normalization(self):
        self.assertEqual(n.normalize_sku("  ab_  001--x "), "AB-001-X")
        self.assertEqual(n.normalize_sku("ＡＢＣ.02"), "ABC.02")
        for value in ("", "---", "bad/sku", "=ABC"):
            with self.subTest(value=value), self.assertRaises(n.RowError):
                n.normalize_sku(value)

    def test_price_formats(self):
        cases = [
            ("$1,234.50", "1234.50", "USD", "auto"),
            ("€1.234,50", "1234.50", "EUR", "auto"),
            ("14,90 EUR", "14.90", "EUR", "auto"),
            ("£9", "9", "GBP", "auto"),
            ("S$12.00", "12.00", "SGD", "auto"),
            ("1 234,50 €", "1234.50", "EUR", "eu"),
            ("1.234", "1234", "USD", "eu"),
            ("12.5", "12.5", "USD", "us"),
            ("Rp 150.000", "150000", "IDR", "eu"),
        ]
        for value, amount, currency, locale in cases:
            with self.subTest(value=value):
                result = n.parse_price(value, default_currency="USD", locale=locale)
                self.assertEqual(result[0], Decimal(amount))
                self.assertEqual(result[1], currency)

    def test_dollar_sign_uses_default_currency(self):
        amount, currency, _ = n.parse_price("$20", default_currency="AUD")
        self.assertEqual((amount, currency), (Decimal("20"), "AUD"))
        _, currency, warnings = n.parse_price("$20")
        self.assertEqual(currency, "USD")
        self.assertIn("ambiguous_currency", warnings)

    def test_invalid_prices(self):
        for value in ("", "-2", "(3.00)", "call for quote", "NaN", "1,23,456", "$€10", "12.", "ZZZ 10"):
            with self.subTest(value=value), self.assertRaises(n.RowError):
                n.parse_price(value, default_currency="USD")

    def test_currency_errors(self):
        with self.assertRaises(n.RowError) as caught:
            n.parse_price("€10", row_currency="USD")
        self.assertEqual(caught.exception.code, "currency_conflict")
        with self.assertRaises(n.RowError) as caught:
            n.parse_price("10")
        self.assertEqual(caught.exception.code, "missing_currency")

    def test_ambiguous_separator_is_reported(self):
        amount, _, warnings = n.parse_price("1,234", default_currency="USD")
        self.assertEqual(amount, Decimal("1234"))
        self.assertIn("ambiguous_separator", warnings)

    def test_rounding(self):
        self.assertEqual(n.money(Decimal("1.005"), "USD"), "1.01")
        self.assertEqual(n.money(Decimal("1500.5"), "JPY"), "1501")

    def test_shopify_variants_and_image_rows(self):
        rows, issues = n.load_feed(ROOT / "samples/shopify.csv")
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[1].data["title"], "Everyday Cotton Tee")
        self.assertEqual(rows[0].data["barcode"], "0012345678905")
        self.assertIn("additional_image_skipped", [i["code"] for i in issues])
        products, _, _ = n.normalize_feeds(rows, n.Options(default_currency="USD"))
        self.assertEqual(products[0]["handle"], products[1]["handle"])

    def test_woocommerce_sale_prices(self):
        rows, _ = n.load_feed(ROOT / "samples/woocommerce.csv")
        products, issues, _ = n.normalize_feeds(rows, n.Options())
        notebook = products[0]
        self.assertEqual(notebook["price"], "9.60")
        self.assertEqual(notebook["compare_at_price"], "12.00")
        self.assertEqual(notebook["category"], "Stationery")
        _, exported = n.export_products(products, "woocommerce")
        self.assertEqual(exported[0]["Regular price"], "12.00")
        self.assertEqual(exported[0]["Sale price"], "9.60")
        parent = next(i for i in issues if i["code"] == "woo_parent_skipped")
        self.assertEqual(parent["severity"], "info")

    def test_european_semicolon_feed(self):
        rows, _ = n.load_feed(ROOT / "samples/supplier-eu.csv")
        self.assertEqual(len(rows), 6)
        products, issues, _ = n.normalize_feeds(rows, n.Options(locale="eu"))
        self.assertEqual(products[0]["price"], "1299.00")
        self.assertEqual(products[0]["currency"], "EUR")
        codes = {i["code"] for i in issues}
        self.assertTrue({"invalid_price", "invalid_stock", "missing_stock"} <= codes)

    def test_excel_and_sheet_selection(self):
        rows, _ = n.load_feed(ROOT / "samples/supplier.xlsx")
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0].data["barcode"], "000012340001")
        products, _, _ = n.normalize_feeds(rows, n.Options())
        self.assertEqual(products[1]["stock"], "0")
        self.assertEqual(products[1]["currency"], "SGD")
        with self.assertRaises(n.FeedError):
            n.load_feed(ROOT / "samples/supplier.xlsx", sheet="Unknown")

    def test_excel_shared_strings(self):
        path = self.dir / "shared.xlsx"
        with zipfile.ZipFile(path, "w") as z:
            z.writestr("xl/workbook.xml", '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
            z.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>SKU</t></si><si><r><t>Na</t></r><r><t>me</t></r></si><si><t>Price</t></si></sst>')
            z.writestr("xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>x-1</t></is></c><c r="B2" t="inlineStr"><is><t>Example</t></is></c><c r="C2"><v>5</v></c></row></sheetData></worksheet>')
        rows, _ = n.load_feed(path)
        self.assertEqual(rows[0].data["title"], "Example")
        self.assertEqual(rows[0].data["price"], "5")

    def test_identical_duplicates(self):
        products, issues, summary = self.process("sku,title,price,stock\na_1,Item,5,2\nA-1,Item,5.00,2\n")
        self.assertEqual(len(products), 1)
        self.assertEqual(summary["duplicate_rows"], 1)
        self.assertIn("duplicate_identical", [i["code"] for i in issues])

    def test_conflicting_duplicate_policies(self):
        content = "sku,title,price,stock\nA,Item,5,2\nA,Item,7,3\n"
        first, issues, _ = self.process(content, duplicates="first")
        last, _, _ = self.process(content, duplicates="last")
        rejected, _, summary = self.process(content, duplicates="reject")
        self.assertEqual(first[0]["price"], "5.00")
        self.assertEqual(last[0]["price"], "7.00")
        self.assertEqual(rejected, [])
        self.assertEqual(summary["quarantined_rows"], 2)
        self.assertIn("duplicate_conflict", [i["code"] for i in issues])

    def test_invalid_rows_are_excluded(self):
        products, issues, summary = self.process(
            "sku,title,price,stock\n"
            "A,,5,1\n"
            "B,Bad stock,5,-1\n"
            "C,Good,5,0\n"
            ",No SKU,5,1\n"
            "D,Extra,5,1,unexpected\n"
        )
        self.assertEqual([p["sku"] for p in products], ["C"])
        self.assertEqual(summary["invalid_or_skipped_rows"], 4)
        self.assertIn("malformed_row", [i["code"] for i in issues])

    def test_compare_price_validation(self):
        products, issues, _ = self.process("sku,title,price,compare_at_price\nA,Item,10,8\nB,Other,10,10\n")
        self.assertEqual(len(products), 1)
        self.assertEqual(products[0]["compare_at_price"], "")
        self.assertIn("invalid_compare_price", [i["code"] for i in issues])

    def test_currency_conversion(self):
        products, issues, _ = self.process(
            "sku,title,price\nA,Item,EUR 10\nB,Other,GBP 10\n",
            target_currency="USD", rates={"EUR": Decimal("1.10")},
        )
        self.assertEqual(len(products), 1)
        self.assertEqual(products[0]["price"], "11.00")
        self.assertEqual(products[0]["currency"], "USD")
        self.assertIn("missing_exchange_rate", [i["code"] for i in issues])

    def test_invalid_rates(self):
        for value in ("0", "-1", "NaN", True, "abc"):
            path = self.dir / "rates.json"
            path.write_text(json.dumps({"target": "USD", "rates": {"EUR": value}}))
            with self.subTest(value=value), self.assertRaises(n.FeedError):
                n.parse_rates(path)

    def test_custom_mapping_and_tsv(self):
        source = self.feed("Article No\tArticle Description\tCost to Customer\nX1\tCustom\t4\n", "custom.tsv")
        out = self.dir / "out"
        status = self.cli(source, "--mapping", ROOT / "samples/mapping.example.json", "--default-currency", "USD", "-o", out)
        self.assertEqual(status, 0)
        self.assertEqual(self.csv(out / "products.csv")[0]["title"], "Custom")

    def test_unique_handles_for_different_products(self):
        products, issues, _ = self.process("sku,title,price\nA,Same Name,4\nB,Same Name,5\n")
        self.assertNotEqual(products[0]["handle"], products[1]["handle"])
        self.assertIn("handle_conflict", [i["code"] for i in issues])

    def test_multiline_csv_reports_physical_line(self):
        rows, _ = n.load_feed(self.feed('sku,title,price\nA,"First\nitem",4\n\nB,Second,5\n'))
        self.assertEqual([r.row for r in rows], [2, 5])
        self.assertEqual(rows[0].data["title"], "First item")

    def test_formula_protection(self):
        source = self.feed("sku,title,price\nA,=2+2,4\n")
        out = self.dir / "out"
        self.assertEqual(self.cli(source, "--default-currency", "USD", "-o", out), 0)
        self.assertEqual(self.csv(out / "products.csv")[0]["title"], "'=2+2")
        self.assertEqual(self.cli(source, "--default-currency", "USD", "-o", out, "--force", "--allow-formulas"), 0)
        self.assertEqual(self.csv(out / "products.csv")[0]["title"], "=2+2")

    def test_combined_cli_and_strict_exit(self):
        out = self.dir / "out"
        status = self.cli(
            ROOT / "samples/shopify.csv", ROOT / "samples/woocommerce.csv",
            ROOT / "samples/supplier-eu.csv", ROOT / "samples/supplier.xlsx",
            "--default-currency", "USD", "--rates", ROOT / "samples/rates.example.json",
            "--baseline", ROOT / "samples/baseline.csv", "--target", "shopify",
            "--strict", "-o", out,
        )
        self.assertEqual(status, 1)
        products = self.csv(out / "products.csv")
        self.assertEqual(len(products), 10)
        self.assertEqual(products[0]["Status"], "draft")
        self.assertEqual(products[1]["Handle"], products[0]["Handle"])
        self.assertEqual(products[1]["Title"], "")
        report = json.loads((out / "report.json").read_text())
        changed = [i["field"] for i in report["issues"] if i["code"] == "baseline_changed"]
        self.assertEqual(set(changed), {"price", "stock"})
        self.assertIn("baseline_missing", [i["code"] for i in report["issues"]])
        self.assertEqual(len(self.csv(out / "discrepancies.csv")), len(report["issues"]))

    def test_mixed_currency_warning(self):
        source = self.feed("sku,title,price\nA,One,USD 4\nB,Two,EUR 5\n")
        out = self.dir / "out"
        self.assertEqual(self.cli(source, "--target", "woocommerce", "-o", out), 0)
        report = json.loads((out / "report.json").read_text())
        self.assertIn("mixed_currencies", [i["code"] for i in report["issues"]])

    def test_overwrite_and_input_protection(self):
        source = self.feed("sku,title,price\nA,Item,4\n", "products.csv")
        original = source.read_bytes()
        self.assertEqual(self.cli(source, "--default-currency", "USD", "-o", self.dir, "--force"), 2)
        self.assertEqual(source.read_bytes(), original)
        out = self.dir / "out"
        self.assertEqual(self.cli(source, "--default-currency", "USD", "-o", out), 0)
        self.assertEqual(self.cli(source, "--default-currency", "USD", "-o", out), 2)

    def test_file_level_errors(self):
        with self.assertRaises(n.FeedError):
            n.load_feed(self.feed("name,price\nItem,4\n"))
        with self.assertRaises(n.FeedError):
            n.load_feed(self.feed("", "empty.csv"))
        bad = self.dir / "bad.xlsx"
        bad.write_text("not a workbook")
        with self.assertRaises(n.FeedError):
            n.load_feed(bad)

    def test_alternative_encoding(self):
        path = self.dir / "encoded.csv"
        path.write_bytes("sku,title,price\nA,Café,4\n".encode("cp1252"))
        with self.assertRaises(n.FeedError):
            n.load_feed(path)
        rows, _ = n.load_feed(path, encoding="cp1252")
        self.assertEqual(rows[0].data["title"], "Café")


if __name__ == "__main__":
    unittest.main()
