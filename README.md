# Product Migration Pipeline — WooCommerce → Shopify

Python data pipeline used to migrate a wholesale apparel catalog
(chaseusaapparel.com / RND Apparel) from a supplier spreadsheet through
WooCommerce and on to Shopify — building the product CSVs that each platform
imports, complete with color/size variants, size-run metadata, and images.

```
  rnd2026.xlsx                    WooCommerce                     Shopify
  (supplier catalog)              product CSV                     product CSV
        │                              │                              │
        │  xlsx_to_woocommerce.py      │  woocommerce_to_shopify.py   │
        └────────────────────────────▶ ┼ ────────────────────────────▶
           variable products,             regroup by Handle,
           Color/Size attributes,         Color→Option1, Size→Option2,
           size-run meta, price report    one row per variant + images
```

## The two stages

### 1. `xlsx_to_woocommerce.py` — supplier spreadsheet → WooCommerce
Parses a multi-sheet supplier workbook (`LADIES`, `MENS`, `KIDS`, `PIJAMAS`),
which use different column layouts, and emits a WooCommerce **product import
CSV**:
- Builds `variable` products with a `variation` row per color.
- Normalizes messy color codes (`BLK`→`Black`, `H.GREY`→`Heather Gray`, …).
- Derives gender/category, titles, and per-case size-run metadata
  (`Meta: _chase_size_runs`).
- Writes a report of products with **missing prices** or **no colors**.

```bash
python3 xlsx_to_woocommerce.py rnd2026.xlsx woocommerce_import.csv report.txt
```

> The source workbook (`rnd2026.xlsx`) is proprietary and **not** included.
> See `data/sample_woocommerce_import.csv` for an example of the output.

### 2. `woocommerce_to_shopify.py` — WooCommerce → Shopify
Reads a WooCommerce **product export CSV** and produces a Shopify **product
import CSV**:
- Groups WooCommerce `variable` + `variation` rows under a Shopify `Handle`.
- Maps the `Color` / `Size` attributes to `Option1` / `Option2` (detected by
  attribute *name*, since column order varies).
- Emits one row per Color × Size variant, carries the variant price, and
  appends the product's images as image rows.
- Handles variations linked either by SKU or by `id:<ID>`, plus `simple`
  products.

```bash
python3 woocommerce_to_shopify.py woocommerce_export.csv shopify_import.csv \
    --vendor "RND Apparel" --inventory 0
```

> This stage is a **clean reconstruction** of the migration (the original was
> run inline and not saved). It slugifies titles into handles, so generated
> handles may differ from any hand-curated handles in the live store.

## Quick start

```bash
python3 -m pip install -r requirements.txt

# Run stage 2 on the included sample and inspect the result:
python3 woocommerce_to_shopify.py data/sample_woocommerce_export.csv /tmp/out.csv
```

## Sample data (`data/`)

| File | What it is |
|------|------------|
| `sample_woocommerce_import.csv` | Example **output of stage 1** (WooCommerce import format) |
| `sample_woocommerce_export.csv` | Example **input to stage 2** (WooCommerce export format) |
| `sample_shopify_import.csv`     | **Output of stage 2** run on the sample above |

### ⚠️ Data has been sanitized
These are trimmed samples with sensitive data removed:
- **Cost-of-goods columns removed** (`_woosea_cost_of_good_sold`, `Cost per item`).
- **All prices genericized to `9.99`** — this storefront's real pricing is
  wholesale and login-gated, so no actual prices are published here.

Product names, SKUs, categories, and image URLs are already public on the
storefront and are kept so the pipeline is demonstrable.

---

Shared publicly with permission from the company.
