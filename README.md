Purchasing Intelligence 2026, CBD-only. Synthetic demonstration source data. No Outlook.

Install: pip install -r requirements.txt
Run: streamlit run app.py

New offer ID: CBD-YYYY-NNNNNN, generated from SQLite auto-increment and UTC year. One ID per uploaded file; all its material rows share it. Exact duplicate file (SHA256) returns the original ID and does not append again.

CBD_OFFERS: Supplier Code | Material Code | Offered Unit Price | 2026 Annual Volume | Tool Cost. Tool Cost can be blank.

Upon upload: append every offer row to bottom of numune_2026.xlsx, regardless of prior offers from same supplier. Existing APPROVED rows and Price Database remain unchanged. New rows have Sample Status NEW OFFER, Offer Status PENDING, Offer Record No, UTC timestamp, original filename. Archive original XLSX in data/cbd_archive/SUP-XX/CBD-YYYY-NNNNNN.xlsx. SQLite holds offer and price comparison history. Approving updates only the approved current-price rows; monthly 2026 purchases remain unchanged.

IMPORTANT: for deployment, set PURCHASING_DATA_DIR to a persistent mounted disk. GitHub and temporary Streamlit Community Cloud storage alone do not guarantee persistence. Use backups, authentication, locking, and multiuser transaction safeguards before production.

V4 volume rule: CBD annual volume is displayed for discrepancy information only. The savings calculation always uses the sum of Purchase Qty for the matching Supplier Code + Material Code, Year=2026, Month 1..12, from tedarikci_bazinda.xlsx. Streamlit dashboard allows selection of a Material Code and displays supplier-level current prices and automatically calculated volumes. A missing source volume is an error, not zero.

## V5 CBD sheet autodetection
The application selects the worksheet containing exactly the five required CBD headers, regardless of worksheet name. If multiple sheets match, CBD_OFFERS is preferred; otherwise ambiguous workbooks are rejected. The archive viewer uses the same parser.

## V6 Interactive dashboard
- Management dashboard with supplier/material filters, spend KPIs, monthly trends, category donut, supplier bar and detailed source price matrix.
- Price comparison dashboard with supplier/material/status/impact filters, net savings chart, current-vs-offer scatter, sortable grid and CSV exports.
- CBD preview with side-by-side prices and explicit save button (avoids automatic writes on Streamlit reruns).
- Numune offer history, original source Excel downloads, supplier CBD archive, price approval retained.
- Data stays in `PURCHASING_DATA_DIR` if configured; for upgrades, retain the existing persistent data directory rather than replacing it with the ZIP's demonstration data.
- Pending savings across alternative quotes are scenario totals, not realizable aggregated savings.

## V7 Unified dashboard and persistent offer chart selection
Dashboard contains management KPI, supplier/category/monthly charts, plus all archived CBD price comparison, savings/loss, gross/net and scatter plots. Select one or more archived CBD record numbers; source is SQLite rather than the last uploaded file. Negative net outcomes use categorical red instead of a misleading continuous gradient. Monthly chart displays source values without invented variation. Refresh does not delete offers, but UI selection defaults to newest offer in a new browser session.

## V8 Annual-only dashboard
Removed all monthly spend/volume charts and the pending-CBD aggregate impact chart. Annual supplier quantities are sourced from the 2026 volume aggregation. Annual spend is a current-price-based estimate, not historical transaction spend. Individual archived CBD selection, price comparison, savings/loss, and gross/net charts remain.
