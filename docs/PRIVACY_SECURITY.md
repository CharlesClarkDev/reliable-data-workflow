# Privacy and security notes

- Demo records are entirely invented. Email addresses use the reserved `.example` domain; names, addresses, order IDs, and transaction IDs are fictional.
- The program has no network calls, secrets, telemetry, or external service dependencies.
- Inputs are read without modification. Output data can contain names, addresses, email addresses, order values, and tracking data from real source files. Store it only in an approved location and remove it according to your data-retention rules.
- Do not commit real exports or generated reports. `artifacts/` is ignored by Git.
- Formula-like text is escaped in spreadsheet-compatible outputs to reduce formula injection risk. Review any export before importing it into another system.
- Run logs include the run ID, counts, and completion status only; they do not include source rows or customer details.
- XLSX may contain formulas or external links from a source workbook. The adapter reads cell values and does not evaluate formulas; formula cells without cached values may be read as blank. Prefer trusted exports and CSV where practical.
- Core-property XML normalization parses only the workbook generated during the same run; XML from source inputs is never parsed.
