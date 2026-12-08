# Rekonsiliasi SRV dan PR

Skrip ini membuat workbook Excel untuk membandingkan retur SRV dengan detail PR per tahun dokumen pada 2022–2025.

```sh
python -m pip install openpyxl xlsxwriter
python rekonsiliasi.py "Report SRV.xlsx" "Rekap PR.xlsx" "Hasil Rekonsiliasi.xlsx"
```

Gunakan workbook SRV dengan tab tahunan 2022–2025 dan workbook PR dengan tab `PR 2022-2025`. Skrip mengambil kolom hingga Price dan menghitung subtotal sebagai QTY × Price.

Pasangan memakai tahun dokumen dan harga yang sama. Pembersihan nama mengabaikan gramasi dan mempertahankan kode angka produk. Kandidat nama yang ambigu muncul dengan status Perlu cek. Tab Cek Beda Harga membantu meninjau nama yang sama setelah normalisasi dengan daftar harga yang berbeda.

Tab detail menyertakan nomor baris sumber dan ID grup. Workbook sumber dan hasil diproses secara lokal.


## Rekonsiliasi per nomor SRV

```sh
python rekonsiliasi_dokumen.py "Input PR SRV.xlsx" "Report SRV.xlsx" "Rekap PR.xlsx" "Referensi Detail Retur.xlsx" hasil
```

Gunakan input dengan tab `PR` dan `SRV` seperti template dua tab. Untuk periode ini, tab SRV pada input memuat tahun 2022, sedangkan detail 2023–2025 diambil dari report SRV. Rujukan No SRV diambil dari kolom `remark` pada rekap PR atau kolom opsional `No SRV (jika ada)` pada input. Detail faktur yang dirujuk tetapi belum ada dalam data SRV dicari pada tab rincian di workbook referensi.

Skrip membuat template kosong dan workbook hasil. Tab **Rekon per No SRV** membandingkan subtotal QTY × Price per faktur dan nama barang. Tab **Subtotal Produk** membandingkan semua barang per tahun secara terpisah. Jalankan skrip secara lokal dengan workbook sumber.
