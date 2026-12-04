# Lift data processing pipeline · Python

**Vadim Ivanov · ETL, data quality, enrichment and analytical reporting.**

An executable demonstration of processing heterogeneous Excel exports: schema mapping, cleaning, duplicate detection, API enrichment, streaming Excel export, pivot tables and charts.

**Every business value is fictional.** Manufacturers are labelled “Завод 1”, “Завод 2”, etc. Locations, organisations, model names, dates, identifiers, volumes and distributions are generated independently from production data. The conditional year axis is fictional. No production data or market statistics are included. Saved notebook outputs and charts are regenerated from this synthetic dataset.

The API is a local stub. The demo requires no credentials or network access after dependencies are installed. Phone numbers use the nonexistent `000` area code; email addresses use `example.com`.

```bash
python -m pip install -r requirements.txt
python run_demo.py
```

The pipeline keeps the implementation of normalisation, provenance flags, near-duplicate handling, pagination, batching, retries, matching by number and year, nearest-year enrichment and memory-efficient Excel export.

See the [Russian README](README.md) for the processing stages, file structure and demonstration charts.
