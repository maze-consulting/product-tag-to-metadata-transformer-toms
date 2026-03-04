# Toms Product Transformer

This repository contains a small tool to transform product CSV files and produce CSV or XML product exports via `transform_csv.py`.

## Requirements

- Python 3.8+
- Install dependencies:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Running `transform_csv.py`

Run the transformer with Python from the repository root:

```bash
python transform_csv.py [options]
```

Note: Run `python transform_csv.py --help` to see the exact flags supported by your version of the script.

### Common workflows

- Export CSV -> CSV

```bash
python transform_csv.py --input data/products.csv --output export/products_export.csv --format csv
```

- Export CSV -> XML (with optional template)

```bash
python transform_csv.py --input data/products.csv --output export/products.xml --format xml --template impex/product_template.xml
```

If `transform_csv.py` supports reading from stdin you can pipe input:

```bash
cat data/products.csv | python transform_csv.py --format xml > export/products.xml
```

## Output

- CSV exports: comma-separated CSV written to the file passed with `--output`.
- XML exports: XML file written to the `--output` path; if a template is provided the output structure will follow that template.

## Troubleshooting

- If you see an error about missing packages, ensure your virtual environment is activated and run `pip install -r requirements.txt`.
- If the script flags above don't match, run `python transform_csv.py --help` to confirm the exact option names.
- Ensure the `export/` directory exists and is writable before writing output.

## Contact

If you want, I can open `transform_csv.py` and update this README with exact flags and any additional examples—just tell me to proceed.
