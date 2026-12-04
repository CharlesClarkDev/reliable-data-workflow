# Architecture

The command-line layer validates arguments and emits concise status. `config.py` checks the versioned YAML contract. `inputs.py` reads supported formats as text. `normalize.py` canonicalizes headers and parses configured dates/statuses/Decimal amounts. `workflow.py` owns row classification, validation, exact-ID joins, accounting invariants, and run metrics. `reporting.py` writes escaped CSV and a formatted workbook.

Fatal file/schema/configuration errors stop before output reports are created. Record-level issues remain in the exception output. The design uses in-memory dataframes sized for small recurring exports; it is not intended for very large datasets or concurrent multi-user workloads.
