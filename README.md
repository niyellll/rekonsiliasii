# Rekonsiliasi SRV dan PR

Skrip ini membuat workbook Excel untuk membandingkan retur SRV dengan detail PR per tahun dokumen pada 2022–2025.

```sh
python -m pip install openpyxl xlsxwriter
python rekonsiliasi.py "Report SRV.xlsx" "Rekap PR.xlsx" "Hasil Rekonsiliasi.xlsx"
```

Gunakan workbook SRV dengan tab tahunan 2022–2025 dan workbook PR dengan tab `PR 2022-2025`. Skrip mengambil kolom hingga Price dan menghitung subtotal sebagai QTY × Price.

Pasangan memakai tahun dokumen dan harga yang sama. Pembersihan nama mengabaikan gramasi dan mempertahankan kode angka produk. Kandidat nama yang ambigu muncul dengan status Perlu cek. Tab Cek Beda Harga membantu meninjau nama yang sama setelah normalisasi dengan daftar harga yang berbeda.

Tab detail menyertakan nomor baris sumber dan ID grup. Workbook sumber dan hasil diproses secara lokal.
