# Reliable Data Workflow

**Turn recurring order, payment, and fulfillment exports into a clean Excel report and a review-ready exception list with one repeatable command.**

> **Original portfolio demonstration.** This repository and every included record are fictional and synthetic. It is not client work and has not been used in production.

## The problem

A small business may receive three exports with drifting headers, inconsistent dates, repeat rows, missing values, and records that do not line up. Manual cleanup can obscure which row was retained and why totals differ.

## What it does

The utility reads CSV or XLSX exports as text, maps configured aliases, normalizes dates/statuses/money, validates rows, separates exact duplicates from same-key conflicts, and reconciles accepted records on exact IDs. It writes a normalized order CSV, a visible exception queue, a formatted workbook, a machine-readable summary, and a timestamped log. Conflicting rows are not selected automatically.

### Before

Three unrelated exports with inconsistent labels and formats, plus manual row-by-row comparison.

### After

One command produces consistent outputs, counts every source row in one mutually exclusive accounting category, and leaves uncertain records visible for review.

## Quick start

Requires Python 3.11 or newer. The following commands are tested from a clean checkout on POSIX:

```bash
python -m venv .venv
. .venv/bin/activate
python -m pip install -e ".[dev]"
python -m reliable_data_workflow validate-config --config examples/demo/config.yml
python -m reliable_data_workflow run \
  --config examples/demo/config.yml \
  --input examples/demo/input \
  --output artifacts/demo \
  --run-id demo-2026-12 \
  --as-of 2026-12-01T12:00:00Z
```

On Windows PowerShell, activate with `.venv\Scripts\Activate.ps1` and run the same `python -m ...` commands (use one line for the run command or PowerShell backticks). A ready-to-run helper is `scripts/demo.ps1`; POSIX users can use `scripts/demo.sh`.

## Inputs and configuration

The configuration is an explicit versioned YAML contract. It lists required source columns, aliases, required row fields, allowed date formats, money fields, status/carrier mappings, source filenames, and exact reconciliation tolerance. Run `validate-config` before processing. All three sources must be present and have required columns. CSV and XLSX readers load cell values as text to preserve identifiers such as `000101`; source files are never rewritten.

See [the configuration reference](docs/CONFIGURATION.md) and the working [demo config](examples/demo/config.yml). Add aliases or accepted values explicitly when a supplier changes its schema. An input header that maps to two canonical fields, or multiple input headers that map to one field, fails rather than guessing.

## Validation and reconciliation

- Dates must match one configured format. Money is parsed with `Decimal` and rounded to cents using Python's explicit decimal quantization behavior (half-even).
- Required-field, date, money, and enum errors are emitted as row exceptions.
- Exact duplicate equality is assessed after the configured header, date, status, text, and money normalization. The first normalized row is retained and later copies are classified as duplicates. Distinct rows sharing an order, transaction, or shipment key are conflicts. If a distinct sibling is invalid, otherwise-valid rows under that key are conflicts too; none is selected automatically.
- Payments and fulfillment rows join only by exact `order_id`. Accepted payments with an unsupported status are excluded as invalid. Payments/shipments without an accepted order are unmatched. Orders without a payment or shipment remain visible in reconciliation results.
- Every input row belongs to exactly one of accepted, duplicate, invalid, conflicting, or unmatched. An internal invariant fails the run if counts do not add up.
- Formula-like strings from input are prefixed with an apostrophe before writing CSV or Excel. This is a spreadsheet safety measure, not a guarantee for every downstream importer.
- Missing files, required headers, unreadable inputs, or invalid YAML fail with a nonzero exit code before a success workbook is written.

## Outputs

The output directory is managed as one completed workflow run. The utility generates and validates all five outputs in a private sibling staging directory, then promotes the complete directory. A failed run leaves the previous completed result byte-for-byte intact; an existing directory with unrelated files is never replaced. The output directory contains `normalized_orders.csv`, `exceptions.csv`, `workflow_report.xlsx`, `run_summary.json`, and `workflow-<run-id>.log`. Workbook sheets are Summary, Reconciled Orders, Exceptions, and Run Metadata. Headers are frozen, filters are enabled, widths are sized for reading, totals use currency formatting, and exceptions remain visible. The log records the run result but not input rows or customer fields.

Byte-for-byte reproducibility of the core artifacts requires fixed input files, configuration, `--run-id`, `--as-of` timestamp, and installed dependency versions. The timestamped text log is intentionally time-varying; workbook serialization can differ across dependency versions even when workbook content is logically identical.

## Verification

```bash
python -m pytest
ruff check .
ruff format --check .
python -m pip install -e ".[dev]"
```

The demonstration and tests use synthetic inputs only. GitHub Actions runs lint, format checks, tests, package installation, wheel build, configuration validation, and the fixed-ID demo on Python 3.11, 3.12, and 3.13.

## Privacy and security

See [privacy and security notes](docs/PRIVACY_SECURITY.md). Included data uses `.example` email domains, fictional names and addresses, and invented transaction IDs. The utility does not call external services. Treat real exports as sensitive: keep them out of source control, use an approved local environment, restrict output access, and securely handle generated reports according to your organization’s policy.

## Limitations and out of scope

This is a focused local utility, not a hosted service. It does not infer fuzzy matches, resolve conflicting records, determine accounting truth, or replace human review. It does not provide bookkeeping, tax, fraud, compliance, or financial advice. Live APIs, scraping, browser automation, cloud hosting, email, scheduling, PDF/OCR, machine learning, dashboards, and database deployment are out of scope.

## Repository map

```text
reliable_data_workflow/  configuration, input adapters, normalization, workflow, reporting, CLI
examples/demo/          synthetic YAML config and three messy exports
tests/                  focused unit and end-to-end checks
docs/                   configuration, privacy, architecture, capture checklist
scripts/                POSIX and PowerShell demo helpers
```

See the truthful [case study](CASE_STUDY.md) for the fictional workflow, demonstrated output, and commercial relevance.
