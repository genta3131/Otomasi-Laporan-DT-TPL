# RANCANGAN TEKNIS — APLIKASI CSV TO EXCEL DT (Tahap 2)

Status: disetujui; Tahap 3 (implementasi) dan Tahap 4 (pengujian) selesai. 14 unit test lulus; uji HTTP upload/download berhasil.

## Keputusan yang sudah disetujui di Tahap 1
- 4 kolom CSV tanpa pasangan di DT (Area, GPS Status, GPS Accuracy (m), Remarks) -> sheet "Detail".
- Tanggal -> teks "dd MMM yyyy", jam dibuang.
- Latitude/Longitude -> desimal apa adanya dari CSV, format `General` (keputusan revisi; tidak lagi dikali 1.000.000).
- Slicer "Nama Driver/Motoris" tidak dipertahankan (openpyxl menghapusnya saat save).
- Sheet2 (referensi driver) tetap disertakan di file hasil.
- File asli tidak pernah diubah.

## Fakta hasil analisis
- Folder berisi 2 file .xlsx + 1 file .csv (bukan 3 file Excel).
- Data_Employee.xlsx Sheet1 = referensi NIK/Nama/Job Title (5 baris), identik dengan DT Sheet2.
- DT 26-11-2026.xlsx Sheet1 = template: A1:G27, Table1 (TableStyleMedium2, tanpa row/column stripes), autoFilter, font Aptos Narrow 11, tanpa freeze/CF/formula.
- CSV: UTF-8 tanpa BOM, delimiter koma, semua field diapit kutip, 100 baris data.
- Header CSV adalah "Driver NIK", bukan "NIK" -> parser harus menerima keduanya.
- NIK referensi bertipe angka (32, 80, 1566, 1729, 1747); CSV bertipe teks dengan leading zero ('0032','0080','1566','1729') -> normalisasi wajib.
- Koordinat: template DT menyimpan -6117656 / 106783068 untuk customer yang sama dengan CSV -6.117656 / 106.783068 (faktor 1.000.000). Fakta ini dicatat, tetapi setelah review pengguna tidak dipakai lagi: hasil memakai desimal CSV.
- CSV memiliki 4 tanggal berbeda (24-27 Nov 2026); DT contoh hanya 26 Nov 2026.

## Pemetaan kolom
| CSV | DT | Proses |
|---|---|---|
| CardCode | Kode Customer | posisi 1->4, teks->angka |
| Customer | Nama Customer | posisi 2->5 |
| Area | (sheet Detail) | disalin apa adanya |
| Driver NIK | Nama Driver/Motoris | posisi 4->3, lookup NIK |
| Confirmed At | Tanggal | posisi 5->2, ambil tanggal saja |
| GPS Status | (sheet Detail) | disalin apa adanya |
| Latitude | Latitude | posisi 7->6, desimal apa adanya dari CSV, format General |
| Longitude | Longitude | posisi 8->7, desimal apa adanya dari CSV, format General |
| GPS Accuracy (m) | (sheet Detail) | disalin apa adanya |
| Remarks | (sheet Detail) | disalin apa adanya |
| (dibuat) | No | 1..N |

Detail = No, CardCode, Area, GPS Status, GPS Accuracy (m), Remarks (No sebagai penghubung ke Sheet1).

## Struktur folder
```
dt_automation/
  app.py            Flask: upload, proses, download
  config.py         mapping kolom, header DT, lebar kolom, batas baris
  csv_reader.py     deteksi encoding/delimiter, parsing, validasi
  driver_lookup.py  baca referensi, normalisasi NIK, deteksi bentrok
  transformer.py    mapping, tanggal, koordinat, No, susun Sheet1 & Detail
  excel_writer.py   salin template di memori, isi data, simpan file baru
  templates/index.html
  static/style.css
  tests/
  requirements.txt
  README.md
```

## Alur
Upload CSV (+ opsional upload file driver .xlsx) -> tampilkan daftar tanggal yang ada di CSV -> pilih tanggal (centang / Pilih semua / Hapus semua / rentang Dari–Sampai) -> transformasi -> susun Sheet1 + Detail -> tulis xlsx dari template copy -> ringkasan (total baris, NIK gagal, bentrok) -> download. Nama file hasil memakai tanggal hari ini saat proses. Baris diurutkan dari `Confirmed At` terbaru ke terlama; `No` dan sheet `Detail` ikut disusun ulang.

## Validasi
File tak terbaca, encoding tak dikenal, delimiter tak terdeteksi, header wajib hilang,
baris kolom tidak konsisten, tanggal invalid, koordinat bukan angka, NIK kosong,
NIK bentrok (NIK sama, nama beda -> hentikan), NIK tidak ditemukan (laporkan, tidak hentikan),
baris > 100.000, struktur template berubah. Pesan error dalam bahasa Indonesia.

## Rencana pengujian
- CSV contoh: Sheet1 A1:G101, Detail A1:F101, Sheet2 tetap 6 baris.
- 0032->Imam Sudarto, 0080->Yanto, 1566->Robiana, 1729->Kuswandi.
- Contoh DUNIA SEHAT: lat -6.117656, lon 106.783068; urutan mengikuti `Confirmed At` terbaru.
- Table1 ref A1:G101, format F/G General, font Aptos Narrow 11.
- Kasus negatif: NIK 9999, tanggal rusak, koordinat abc, header diubah.

## Environment
Python 3.14; venv terisolasi di C:/Users/user/AppData/Local/hermes/cache/scratch/docsvenv
dengan openpyxl 3.1.5. Flask perlu dipasang di venv aplikasi saat Tahap 3.
