# Changes

## 1.1.0

- Renamed the production Python module to `positive_balance_kpi`, distribution
  to `positive-balance-kpi`, and primary console command to
  `positive-balance-kpi`. The reference workbook's filename does not restrict
  which country filenames can be processed.
- Added `--country-from-filename` for single-file and folder runs. It copies
  each filename stem exactly and records the country-label source in JSON.
  An explicit per-file country setting overrides the filename label. Currency
  and reporting dates are not inferred from filenames.
- Kept `python -m belgium_kpi`, the old `belgium-kpi` console command, and the
  documented `belgium_kpi.engine` API as compatibility aliases.
- Changed the generic report template identifier to
  `positive-balance-reference-v1`. The reference filename and SHA-256 digest
  remain provenance for the audited calculation rules.
- Recorded openpyxl's unsupported print-area metadata notices under
  `source.reader.ignored_workbook_metadata_warnings` instead of printing those
  notices. Other warnings remain visible.
- Added multiple-country examples and tests. The original calculation rules,
  historical input requirements, and treatment of the manual G34 exception are
  unchanged. A report without those four inputs still correctly reports 15
  unavailable cells for the supplied reference data.

## 1.0.0

Initial reference audit, Base-only calculation engine, structured JSON,
single-file/batch command, independent validation, and source-data handling.
