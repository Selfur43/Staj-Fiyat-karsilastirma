Purchasing Intelligence 2026, CBD-only. Synthetic demonstration source data. No Outlook.

Install: pip install -r requirements.txt
Run: streamlit run app.py

New offer ID: CBD-YYYY-NNNNNN, generated from SQLite auto-increment and UTC year. One ID per uploaded file; all its material rows share it. Exact duplicate file (SHA256) returns the original ID and does not append again.

CBD_OFFERS: Supplier Code | Material Code | Offered Unit Price | 2026 Annual Volume | Tool Cost. Tool Cost can be blank.

Upon upload: append every offer row to bottom of numune_2026.xlsx, regardless of prior offers from same supplier. Existing APPROVED rows and Price Database remain unchanged. New rows have Sample Status NEW OFFER, Offer Status PENDING, Offer Record No, UTC timestamp, original filename. Archive original XLSX in data/cbd_archive/SUP-XX/CBD-YYYY-NNNNNN.xlsx. SQLite holds offer and price comparison history. Approving updates only the approved current-price rows; monthly 2026 purchases remain unchanged.

IMPORTANT: for deployment, set PURCHASING_DATA_DIR to a persistent mounted disk. GitHub and temporary Streamlit Community Cloud storage alone do not guarantee persistence. Use backups, authentication, locking, and multiuser transaction safeguards before production.
