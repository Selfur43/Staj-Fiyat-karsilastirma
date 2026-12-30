# Purchasing Intelligence 2026 | CBD-only

Streamlit + Python + SQLite. Outlook integration deliberately excluded.

## Setup

```bash
pip install -r requirements.txt
streamlit run app.py
```

Three seeded Excel source files under `data/sources/` are **synthetic demonstration data**, not real factory records. 55 unique materials, five anonymous suppliers. Prices are USD/PCS.

## CBD format

Upload an XLSX with exactly one worksheet named `CBD_OFFERS` and exactly five columns in order:

`Supplier Code | Material Code | Offered Unit Price | 2026 Annual Volume | Tool Cost`

`Tool Cost` is optional per row (leave blank). One supplier per file. `Material Code + Supplier Code` must already exist. Annual volume must match the existing 2026 supplier-material volume. Current price is read from the Price Database, not from CBD.

## Lifecycle and calculations

- Upload → automatically archive and validate → calculate gross annual saving `(current - offered) * 2026 volume`, net first-year saving `gross - new one-time tool cost`, net percentage `net / (current * 2026 volume) * 100`.
- Archive original XLSX in `data/cbd_archive/SUP-xx/<uuid>.xlsx`; index, comparisons, and status persist in `data/purchasing.sqlite3`.
- PENDING offer does **not** replace an approved price. It appears in the dashboard and decisions list immediately.
- On explicit approval of an offer line, update matching `Material Code + Supplier Code` cells in **price_database.xlsx** and **numune_2026.xlsx**. Tool cost changes only when supplied. The third file **tedarikci_bazinda.xlsx** remains a 2026 historical monthly purchase snapshot. Approval audit recorded in SQLite.
- Duplicate byte-identical CBDs are deduplicated by SHA-256. If another approval changed the base price, stale offers cannot be approved.

## Persistent hosting

`PURCHASING_DATA_DIR` may point to a **durable mounted volume** containing `sources`, `cbd_archive`, and `purchasing.sqlite3`. This must survive app restarts and deployments. A plain GitHub repository or ephemeral Streamlit Community Cloud disk does not guarantee durable data. Use a persistent VM/volume (for example Azure VM with managed disk), backups, and access controls for production. Never commit confidential real offers to public GitHub.

## Scope and limitations

- The seeded source data and demo CBD offers are synthetic.
- Single-instance SQLite and local Excel files; do not deploy multiple concurrent workers against the same Excel files. Add locking, transactional file storage, user authentication, roles, backups and recovery tests for enterprise use.
- No Outlook, emails, external APIs, or exchange-rate conversion. Tool cost is treated as one-time first-year expenditure. Supplier quotes are assumed USD/PCS.
- Existing historical 2026 purchase volumes are not rewritten by a new offer.
