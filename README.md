# parse-order-classification

Export daily order classification logs to an XLSX workbook.

## Usage

```bash
python3 parse_order_classification.py YYYYMMDD
```

To fill overnight exit data from the next trading day:

```bash
python3 parse_order_classification.py YYYYMMDD --next-date YYYYMMDD
```

The output file is written to the script directory by default.
