# CSV ke Excel DT

Konversi file CSV tracking menjadi Excel berformat DT, dengan lookup NIK menjadi nama Driver.

## Cara menjalankan (komputer ini)

```bash
cd "C:/Users/user/Pictures/Aplikasi otmasi DT/v2/dt_automation"
python -m venv .venv
.venv/Scripts/python.exe -m pip install -r requirements.txt
.venv/Scripts/python.exe app.py
```

Cara paling gampang: klik dua kali `jalankan.bat` — browser akan terbuka sendiri di http://127.0.0.1:5000.

## Kalau dari clone / komputer baru

1. Clone/pull folder `dt_automation` saja sudah cukup.
2. Pastikan Python 3.10+ terpasang.
3. Masuk ke folder `dt_automation`, lalu jalankan sekali:

```bash
python -m venv .venv
.venv/Scripts/python.exe -m pip install -r requirements.txt
```

4. Klik `jalankan.bat` (atau `.venv/Scripts/python.exe app.py`), lalu buka http://127.0.0.1:5000.

Tidak perlu menyalin file Excel dari mana pun. Folder `assets/` sudah berisi `DT 26-11-2026.xlsx` dan `Data_Employee.xlsx`. Aturannya: kalau folder induk berisi file dengan nama yang sama, aplikasi memakai yang di folder induk; kalau tidak ada, otomatis pakai yang di `assets/`. Contoh CSV untuk mencoba ada di `assets/sample_tracking.csv`.

Catatan: `.venv/` sengaja diabaikan oleh `.gitignore`, jadi langkah nomor 3 wajib dilakukan sekali di komputer/clone baru. Hasil yang dibuat aplikasi masuk ke `outputs/` dan juga diabaikan git.

## Pemakaian di browser

1. Pilih file CSV (wajib) dan, kalau perlu, file driver `.xlsx` (opsional).
2. Klik "Lanjut pilih tanggal". Aplikasi menampilkan semua tanggal yang ada di CSV beserta jumlah barisnya.
3. Pilih tanggal: centang satu per satu, klik "Pilih semua" / "Hapus semua", atau isi "Dari"–"Sampai" lalu klik "Terapkan rentang".
4. Klik "Proses & unduh", lalu unduh file Excel dari tombol yang muncul.

Nama file hasil memakai tanggal hari ini saat proses, misal `DT_30-11-2026.xlsx`. Upload disimpan sementara di memori server hanya untuk alur pilih tanggal dan dibuang setelah selesai; tidak ada cache permanen.

## Data Driver

Ada dua cara:
- Kosongkan kolom "File Driver" → aplikasi memakai `Data_Employee.xlsx` di folder induk, atau `assets/Data_Employee.xlsx` kalau file induk tidak ada.
- Isi kolom "File Driver" → aplikasi memakai file .xlsx yang di-upload (berguna untuk driver tambahan). File harus punya sheet `Sheet1` dengan kolom `NIK`, `Nama`, `Job Title`; NIK boleh dengan leading zero (`0032`) atau tanpa (`32`). Nama driver duplikat dengan NIK sama tapi nama berbeda akan ditolak.

## Perilaku

- Referensi driver diambil dari file yang di-upload bila ada, jika tidak dari `Data_Employee.xlsx` (Sheet1); NIK dinormalkan dari leading zero (`0032` -> `32`).
- Sheet1 hasil mengikuti template `DT 26-11-2026.xlsx`: 7 kolom, native table `Table1`, font Aptos Narrow 11. Latitude/Longitude desimal apa adanya dari CSV (misal `-6.185136`), format `General`.
- Kolom CSV tanpa pasangan (Area, GPS Status, GPS Accuracy (m), Remarks) disimpan di sheet `Detail` dan dihubungkan lewat kolom `No`.
- Tanggal diambil dari `Confirmed At`, format `dd MMM yyyy` sebagai teks.
- Baris diurutkan dari yang terbaru ke terlama berdasarkan tanggal + jam `Confirmed At`; `No` diberikan ulang setelah pengurutan dan sheet `Detail` ikut urut.
- NIK yang tidak ditemukan diberi penanda `NIK TIDAK DITEMUKAN` dan ditampilkan di halaman ringkasan.
- Slicer pada template tidak dipertahankan (openpyxl membuangnya saat menyimpan).
- File asli template dan referensi tidak pernah diubah.

## Pengujian

```bash
.venv/Scripts/python.exe -m unittest discover -s tests -v
```
