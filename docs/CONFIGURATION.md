# Configuration reference

The example YAML is the canonical runnable schema. The `version: 1` document contains:

| Key | Meaning |
| --- | --- |
| `files` | Required source filenames relative to `--input`. |
| `sources.<name>.aliases` | Canonical columns and accepted input header names. Canonical names are also recognized. |
| `sources.<name>.required_columns` | Canonical columns that must exist in the input header. |
| `required_fields` | Fields that cannot be blank on an individual row. |
| `required_when` | Conditional fields; e.g. require `tracking` when canonical `status` is `shipped`. |
| `date_formats` | Ordered `datetime.strptime` patterns by canonical date field. |
| `money_fields` | Fields parsed with `Decimal` and quantized to cents. |
| `enums` | Case-insensitive accepted source values mapped to canonical values. An unlisted value is an exception. |
| `reconciliation.amount_tolerance` | Non-negative decimal amount allowed between order total and paid total. Use a quoted YAML string to preserve decimal spelling. |

Each source has required canonical columns. Orders: `order_id`, `order_date`, `customer_name`, `email`, `total`. Payments: `order_id`, `transaction_id`, `payment_date`, `amount`, `status`. Fulfillment: `order_id`, `shipment_id`, `ship_date`, `status`, `carrier`.

Identifiers remain text. Reconciliation is an exact, case-sensitive ID match. This initial version treats transaction ID and shipment ID as source deduplication keys; an exact repeat is a duplicate, while distinct values under the same key are a conflict.
