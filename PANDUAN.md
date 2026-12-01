# Rekap Bank: PDF mutasi menjadi Excel

Semua proses berjalan di komputer Anda. Tidak ada file yang dikirim ke server atau internet.

## Isi folder
| File | Fungsi |
|---|---|
| `rekap_bank.py` | Programnya (klik dua kali, atau `python rekap_bank.py`) |
| `requirements.txt` | Daftar paket Python |
| `build_exe.bat` | Membuat `RekapBank.exe` (Windows) |
| `PANDUAN.md` | Panduan ini |

## Bank yang didukung
- BNI (Laporan Mutasi Rekening Taplus, dan Rekening Koran format lama CR60PR)
- BCA Rekening Giro
- BRI (IBIZ, Laporan Transaksi Finansial, rekening giro)
- Mega (laporan transaksi CMS)
- Mandiri Kopra (Account Statement berupa PDF teks)
- Mandiri Livin' e-Statement (tabungan, PDF teks dengan kolom Nominal +/- dan Saldo)
- Mandiri berupa FOTO/scan tabel (dibaca dengan OCR, lihat bagian bawah)

Bank dikenali otomatis dari isi PDF.

## Pemasangan (sekali saja)
1. Pasang Python 3.9 atau lebih baru dari python.org dan centang **Add Python to PATH**.
2. Buka Command Prompt di folder ini, lalu jalankan `pip install -r requirements.txt`.
3. Hanya untuk PDF foto/scan: pasang Tesseract-OCR dari https://github.com/UB-Mannheim/tesseract/wiki (lokasi bawaan sudah dikenali program).

## Cara pakai
- **Jendela:** klik dua kali `rekap_bank.py` (atau jalankan `python rekap_bank.py`), pilih PDF (boleh banyak), pilih folder tujuan. Log berjalan tampil di jendela, dan program menutup sendiri setelah kotak "Selesai" ditutup.
- **Command line:** `python rekap_bank.py file1.pdf file2.pdf -o hasil` atau `python rekap_bank.py --folder folder_pdf -o hasil`.
- **Aplikasi .exe:** jalankan `build_exe.bat`, hasilnya `dist\RekapBank.exe` (bisa disalin ke komputer lain, jalan offline).

## Hasil
- PDF dari bank dan rekening yang sama (mis. 12 bulan) digabung menjadi **satu file Excel, satu sheet**, berurutan tanggal. Sheet `COA` ikut disalin dari template.
- Nama file: `REKAP BANK <BANK> <NAMA>_<PERIODE> (<NO REKENING>).xlsx`. Contoh: `REKAP BANK MANDIRI EKO RISMANTO_2025 (1840005390206).xlsx`.
- **DEBET = uang masuk, KREDIT = uang keluar.** Kolom NO.AKUN dan KETERANGAN dikosongkan untuk Anda isi, dan rekap per akun di bawah terisi otomatis lewat rumus.
- Di layar, tiap bulan dicocokkan dengan angka di PDF (saldo awal/akhir, total, jumlah transaksi). Tanda `!!` berarti ada yang tidak cocok: periksa sebelum dipakai (bulan hilang, PDF ganda, dll.).

## PDF foto/scan (OCR)
- Dibaca per kolom dengan Tesseract; **saldo berjalan dipakai sebagai pengaman**: nominal dan saldo yang salah baca diganti nilai yang membuat rantai saldo cocok persis.
- Saldo awal tidak tercetak di foto, jadi dihitung dari baris pertama.
- Baris yang meragukan diberi **warna kuning di kolom URAIAN**. Cocokkan baris itu dengan PDF.
- Angka sudah dijaga saldo, tetapi **teks Remark/keterangan bebas** (mis. "beli besi") tidak bisa diverifikasi otomatis dan bisa ada salah huruf. Cek sebagian secara acak.
- Prosesnya lambat (sekitar 20 sampai 60 detik per halaman) dan butuh foto yang cukup jelas.

## Jika ada masalah
- Aplikasi exe tanpa jendela hitam menyimpan jejak error di `rekap_bank_error.log` di folder Temp Windows (`%TEMP%`).
- Kirim file itu atau contoh PDF-nya jika format bank/bulan lain tidak terbaca.

## Bank / format yang belum dikenal (pembaca otomatis)
- **PDF teks:** dibaca otomatis. Program mencari kolom tanggal, nominal, dan saldo, lalu menentukan arah masuk/keluar dengan menguji rantai saldo (saldo = saldo sebelumnya + masuk - keluar). Di semua PDF contoh (BNI, BCA, BRI, Mega, Mandiri), jalur otomatis ini menghasilkan transaksi dan nominal yang sama persis dengan pembaca khusus.
- **PDF foto/scan:** dibaca dengan OCR umum (butuh Tesseract) dan angka yang salah baca dikoreksi dengan rantai saldo. Kalau fotonya terlalu buram (lebih dari 40% baris tidak bisa dipastikan), program berhenti dan meminta pindai ulang minimal 200 dpi, tidak memberi hasil tebakan.
- **Hasil selalu ditandai "PERIKSA".** Bank yang tidak dikenali diberi nama `LAINNYA` di nama file. Baris yang rantai saldonya putus berwarna KUNING di kolom URAIAN. Cocokkan beberapa baris dengan PDF sebelum dipakai.
- Pola yang berhasil dipelajari disimpan di `bank_templates.json` (Windows: `%APPDATA%\RekapBank`, Mac: `~/Library/Application Support/RekapBank`) dan selalu diverifikasi ulang.
- Nama pemilik dan nomor rekening dicari otomatis dari kop PDF. Kalau tidak ketemu, nama dikosongkan dan nomor rekening diambil dari nama file, jadi periksa judul sheet.
