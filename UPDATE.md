# Cara update data Dashboard Rashawl

Dashboard (`index.html`) berisi data yang sudah ditanam langsung di dalam HTML.
Untuk memperbarui:

1. Unduh file terbaru dari Google Drive ke folder `data/` (folder ini tidak ikut di-commit):
   | Nama file di `data/` | Sumber di Drive |
   |---|---|
   | `sales2025.xlsx` | `Data Penjualan Rashawl Seragam 2025` (sheet "Harian Semua Channel" & "Detail Item 2025") |
   | `sales2026.xlsx` | `05_rashawl_sales_2026` (sheet "Harian Semua Channel" & "Detail Item 2026") |
   | `cashbank.xlsx` | `02_cash&bank_rashawl` (sheet Petty Cash, Rek CV, Rek Online, Renni, Kas Besar) |
   | `fin.xlsx` | `04_finance_report_rashawl` (sheet "Laba Rugi") |
2. Jalankan dari root repo:
   ```bash
   pip install pandas openpyxl
   python pipeline/build_data.py   # -> pipeline/sales.json, kas.json, lr.json
   python pipeline/assemble.py     # -> index.html
   ```
3. Cek angka di terminal (saldo per akun harus sama dengan saldo berjalan terakhir di sheet sumber,
   selisih Laba Kotor / Laba Bersih ≈ 0), lalu commit & push.

## Logika data
- **Penjualan**: netto = pembayaran diterima per hari; bruto = netto + voucher. Rincian produk dari rekap item kasir;
  selisih ke total harian = "(Rincian item tidak tersedia)".
- **MDR (estimasi)**: QRIS 0,7% · Debet BCA/Mandiri 0,15% · Kartu Kredit 2% · Cash/Transfer 0%.
- **COGS**: diisi di dashboard (filter "COGS / pcs").
- **Kas & Bank**: saldo end-of-day per akun, satu akun per sheet.
- **Laba Rugi**: dari sheet Laba Rugi finance report; Beban Operasional dipecah ke Marketing / Operasional / Adum
  (lihat `MKT` & `OPS` di `build_data.py`).
