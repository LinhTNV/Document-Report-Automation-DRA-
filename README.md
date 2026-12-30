# Document Report Automation

A local Python prototype that extracts trade-related data from PDF and Word documents with different layouts and generates a standardized Word report. It supports tables, labeled fields and two reusable narrative patterns. Missing or ambiguous records, and unfamiliar text that resembles a trade record, are flagged for review.

## Run

Python 3.10 or newer:

```bash
pip install -r requirements.txt
python main.py samples -o output/report.docx
```

The five fictional samples produce eight accepted records and four review items. An example report is included in `examples/`.

## Approach

- Extract text and tables locally.
- Map different headings or narrative patterns to common fields.
- Check the extracted values and record their source locations.
- Flag unfamiliar text with trade-related keywords, quantities or currency amounts for manual review.
- Generate a Word report with a separate review section.

The prototype uses no AI calls. A future optional AI step could suggest reusable extraction rules from small, approved samples of unfamiliar formats instead of processing entire reports. Rules would need validation before reuse.

## Limitations

Only supported layouts and narrative patterns are extracted. Heuristic review flags cover common record-like signals, not every possible format; unfamiliar text without these signals may still be missed. Review flags are not a guarantee of complete extraction. Scanned PDFs, complex layouts and records spanning paragraphs or pages are not fully supported. Checks are syntactic, not official trade-data validation. No real customer data is included, and large-document performance has not been benchmarked.

## Tests

```bash
pip install -r requirements-dev.txt
python -m unittest -v
```

Run `python generate_samples.py` to recreate the fictional samples. Keep private inputs and outputs outside the repository.
