# E-commerce CSV & Excel Inventory Normalizer

Clean, deduplicate, normalise, and validate product feeds from **Shopify**, **WooCommerce**, and suppliers. Export a consistent catalog or a platform-specific CSV alongside a detailed discrepancy report.

Designed for e-commerce teams and digital agencies migrating catalogs or combining messy supplier spreadsheets. The CLI runs offline using only the Python standard library, including for reading .xlsx workbooks.

## Features

- Reads CSV, TSV, and Excel .xlsx files and combines multiple feeds in one run.
- Detects comma, semicolon, tab, and pipe delimiters.
- Recognises common Shopify, WooCommerce, and supplier column names, with optional custom mapping.
- Normalises SKUs to uppercase and converts spaces and underscores to hyphens.
- Parses US and European price formats using decimal arithmetic.
- Validates currencies and optionally converts prices using your own exchange rates.
- Preserves Shopify variants and their shared product details.
- Retains barcode leading zeros when the source stores them as text.
- Removes identical duplicates and resolves or quarantines conflicting SKUs.
- Optionally compares the cleaned catalog with a previous baseline.
- Exports canonical, Shopify, or WooCommerce CSV.

## Quick start

Requires Python 3.10 or newer. No third-party packages are needed.

```bash
python normalize.py \
  samples/shopify.csv \
  samples/woocommerce.csv \
  samples/supplier-eu.csv \
  samples/supplier.xlsx \
  --default-currency USD \
  --rates samples/rates.example.json \
  --baseline samples/baseline.csv \
  -o output
```

Ready-to-view results are available in [examples/](examples/). All sample data is synthetic and includes deliberately invalid rows and duplicate products.

Example transformations:

| Source field | Before | After |
| --- | --- | --- |
| SKU | tee_black-m | TEE-BLACK-M |
| Price | EUR 14,90 | 16.09 USD with the example rate |
| WooCommerce prices | Regular £12.00, sale £9.60 | Selling price 9.60 GBP, comparison price 12.00 GBP before conversion |

## Export targets

```bash
python normalize.py samples/shopify.csv --default-currency USD --target shopify -o output-shopify
python normalize.py samples/woocommerce.csv --target woocommerce -o output-woocommerce
```

| Target | Export |
| --- | --- |
| canonical | Default. Includes all normalised fields and an explicit currency column |
| shopify | Classic Shopify product CSV headers; groups variants by handle and creates unpublished draft products |
| woocommerce | WooCommerce CSV for simple products, exported as unpublished |

Shopify and WooCommerce use the store's currency and do not include a separate currency column in these exports. Convert all products to a single matching currency before importing. A warning is recorded if a platform export contains mixed currencies. Test imports with a small file first, because stores may customise their imports and platforms may change their requirements.

## Configuration

### Custom column mapping

Create a JSON file mapping source headers to canonical fields. See [samples/mapping.example.json](samples/mapping.example.json).

```json
{
  "Article No": "sku",
  "Article Description": "title",
  "Cost to Customer": "price",
  "Internal Notes": "ignore"
}
```

```bash
python normalize.py custom.xlsx --sheet Products --mapping mapping.json --default-currency GBP -o output
```

Supported mapping fields: sku, title, description, price, regular_price, sale_price, compare_at_price, currency, stock, barcode, brand, category, handle, image, tags, option1_name, option1_value, and ignore. SKU, title, and a price column are required. If several columns map to the same field, the leftmost non-empty value wins and disagreements are reported.

### Currency conversion

[samples/rates.example.json](samples/rates.example.json) contains illustrative rates only:

```json
{
  "target": "USD",
  "rates": {
    "EUR": "1.08",
    "GBP": "1.27",
    "SGD": "0.74"
  }
}
```

Each rate multiplies the source-currency amount. The tool does not fetch exchange rates. Without --rates, each product keeps its original currency. Use --default-currency when some prices do not specify a currency. A bare dollar sign uses the dollar-based default currency if provided; otherwise it is treated as USD with a warning.

### Price formats and duplicates

```bash
python normalize.py samples/supplier-eu.csv --locale eu --duplicates reject --strict -o output
```

- --locale us: comma thousands separators and dot decimal separators.
- --locale eu: dot thousands separators and comma decimal separators.
- --locale auto: infers separators. With both separator types, the last one is the decimal separator. An ambiguous value such as 1,234 is treated as thousands, while 1.234 is treated as a decimal; both cases are reported.

Duplicate policies:

- --duplicates first: keep the first valid product for each SKU (default, based on input order).
- --duplicates last: keep the last valid product.
- --duplicates reject: exclude every version of a conflicting SKU. Identical duplicates are still reduced to one product.

Stock quantities are never added together automatically. Use the discrepancy report to resolve conflicts if supplier inventories need to be summed.

### Other options

| Option | Description |
| --- | --- |
| -o, --output | Output directory; default output |
| --sheet | Excel worksheet name; default is the first sheet |
| --encoding | Text encoding; default UTF-8 with optional BOM. Use cp1252 for Windows-encoded files |
| --baseline | Compare new products with a previous feed; only columns present in the baseline are compared |
| --strict | Still write all outputs, then return exit code 1 if errors were found |
| --force | Replace existing generated files; input files remain protected |
| --allow-formulas | Disable formula protection in products.csv only |

## Outputs and validation

| File | Contents |
| --- | --- |
| products.csv | Cleaned products in the selected export format |
| discrepancies.csv | Source file, row number, SKU, severity, issue code, field, original value, resulting value, and explanation |
| report.json | Summary counts and the same discrepancy records in JSON |

Rows with missing SKUs or titles, invalid prices, conflicting currencies, or negative or fractional stock are excluded. Missing stock is left blank and flagged rather than assumed to be zero. Invalid image URLs are removed with a warning. HTML tags are stripped from descriptions.

By default, CSV text beginning with =, +, -, or @ is prefixed with an apostrophe to reduce spreadsheet formula injection risk. Use --allow-formulas if a downstream system requires the exact original product text. Reports always retain formula protection.

Exit codes: 0 completed, 1 completed with reported errors under --strict, 2 invalid file, configuration, or output path.

## Limitations

- Legacy .xls workbooks are not supported; save them as .xlsx or CSV.
- Excel formulas must have cached values. If Excel has already converted a barcode into a number and lost its leading zeros, those zeros cannot be recovered automatically.
- The exporter keeps one primary image per product and one main Shopify option, and skips additional Shopify image-only rows.
- WooCommerce variable parent products are skipped because they normally have no standalone price. WooCommerce export writes every retained item as a simple product.

## Tests

```bash
python -m unittest discover -s tests -v
```

Or, with pytest installed:

```bash
python -m pytest -q
```

## Work with me

Created by **Alfin Nafiis Nasrullah**. I build Python data-cleaning pipelines, product feed integrations, and inventory automation. Available for one-off catalog cleanup and ongoing collaboration with e-commerce businesses and agencies.

- Portfolio: [katalog-digital.apps.grok.bot](https://katalog-digital.apps.grok.bot)
- GitHub: [@seventeen2007](https://github.com/seventeen2007)

## License

[MIT](LICENSE)
