# Check a telecom service register before a spreadsheet handoff

An account number and service number together identify a line in this review. Two accounts can contain the same service number. A workbook can also show six digits while storing a four-digit number. This command checks the stored cell types and matches literal identifiers against a trusted CSV on your computer. The report contains row numbers and reasons. It omits the identifiers.

## Try the four-line example

Use a fresh directory with Composer 2 and PHP 8.1 or later. Install from the public Git repository:

```sh
composer init --name=example/billing-review --author='Workshop Team <team@example.invalid>' --no-interaction
composer config repositories.bulldogs vcs https://github.com/bulldo-gs/telecom-service-audit
composer require bulldogs/telecom-service-audit:1.0.1
kit=vendor/bulldogs/telecom-service-audit/examples
vendor/bin/telecom-service-audit "$kit/source.csv" "$kit/before.xlsx" Hierarchy
```

This example intentionally exits with code 1. One row matches the reference. Row 3 stores 4110 with a six-zero display mask. Row 4 assigns a known service to the wrong parent. Row 5 stores a long service number as a number. Three reference pairs remain unconfirmed.

```sh
vendor/bin/telecom-service-audit "$kit/source.csv" "$kit/corrected.xlsx" Hierarchy
```

The corrected file contains four exact matches. Its IDs were re-entered as text from the source. Number formatting alone cannot restore digits already lost.

## Use a client's register

1. Keep the original service roster as a CSV with headers `Account` and `Service`. Each identifier must be a string of decimal digits, including any leading zeros. A `Type` column is optional. When present, only `Service` rows are reviewed. Repeated pairs may represent a service split across cost centres.
2. In Google Sheets, set the two columns to **Plain text** before entering the authoritative identifiers. Download the workbook in Microsoft Excel format. In Excel, use text cells for these columns before entering the identifiers. Keep the original CSV separate.
3. Pass the original CSV, candidate XLSX and worksheet name to the command. Exit 0 confirms exact text coverage of the reference, 1 reports held rows or unconfirmed pairs, and 2 reports an input error. Check the affected rows in the original system. An exact pair repeated on two rows counts as two matched rows and one covered identity.
4. Review any cost-centre assignments, percentages, duplicate allocations and invoice totals separately. This check tests identifier preservation. It makes no changes to the workbook or billing system.

Telstra's hierarchy guide shows an import in which the service lost its leading zeros and explains why the parent account is required when service numbers repeat. Its importer can recover some numbers. An integrator preparing a handoff may require exact text before relying on that recovery. [Telstra guide, pp. 8–9 and 16–17](https://www.telstra.com.au/content/dam/shared-component-assets/tecom/support/t-analyst/hierarchies/hierarchy-import-guide.pdf)

The PHP reader can distinguish a numeric cell, its display format, and a text cell. The report reads stored values without calculating spreadsheet formulas. Original synthetic fixtures and code are MIT-licensed. [PhpSpreadsheet cell documentation](https://phpspreadsheet.readthedocs.io/en/latest/topics/accessing-cells/)
