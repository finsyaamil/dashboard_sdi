# tools/update_data.py
python3 -I tools/update_data.py <sdi.xlsx> index.html [--ar piutang.csv] [--so product.csv]
- xlsx = SDI Cash Management Report (Drive 1jZSQWPbsJAojwxitaXaWYkGs9mIzw1LwkqqdEwbGYM8, export ods -> soffice xlsx)
- --ar = tab `data` Data Piutang SDI (Resume) 2026 (CSV); --so = tab Product 2018-2023_SO_Related_SDI (CSV). Tanpa opsi = data lama dipertahankan.
- data_schedule1 #ERROR! -> schedule lama dipertahankan. Idempotent.
