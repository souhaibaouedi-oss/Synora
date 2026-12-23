# Synora

**A local Windows application for Excel product catalog enrichment.**

Synora enriches Excel product catalogs with product information and images found on the web. It provides a simple workflow with a preview before saving the final result.

## Features

- Import `.xlsx` and `.xlsm` workbooks.
- Automatically detect product-related columns.
- Search for product information and images online.
- Monitor processing progress.
- Preview enriched data before saving.
- Keep the original Excel file unchanged.
- No account or API key required.

## Workflow

1. Import an Excel workbook.
2. Check the detected columns.
3. Run the enrichment process.
4. Review the results in the preview.
5. Save the enriched workbook to your chosen location.

Each run creates a separate temporary result. The original workbook is never overwritten.

## Supported Excel Columns

Synora recognizes common English and French column names, ignoring case, accents, spaces, and punctuation.

Supported fields include:

- **Designation:** Product name or description.
- **Reference:** SKU, EAN, product code, etc.
- **Brand:** Manufacturer or brand.
- **Model:** Model name or number.
- **Product URL:** Link to the product page.

At least a **Designation** or **Product URL** column is required. Additional fields can improve product matching.

## Requirements

- Windows (64-bit recommended).
- Python 3.11 or newer for source execution.
- Internet connection for product and image searches.

## Run from Source

```bat
python -m pip install -r requirements.txt
python main.py
```

## Run Tests

```bat
python -m unittest discover -s tests -v
```

## Network & Limitations

Synora uses available web search engines without requiring API keys. Results depend on website availability, search engine access, and anti-bot protections.

Generic images are explicitly identified and are never presented as exact product matches.

Synora processes data locally, but product searches require internet access and may send search queries to external services.

## License

**Proprietary software. Free for individual personal and non-commercial use only.**

All commercial, professional, institutional, and organizational use is strictly prohibited.

Synora is **not open-source software**. Public access to its source code does not grant permission to use, modify, redistribute, or commercially exploit it.

See [LICENSE](LICENSE) for the full terms and conditions.

---

*Developed with care for individuals who need a simpler way to enrich product catalogs.*
