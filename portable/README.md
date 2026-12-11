# DT Automation — versi portable (desktop)

Aplikasi desktop konversi CSV tracking menjadi Excel DT, berjalan sebagai satu `.exe`
(tanpa browser, tanpa `.bat`). Logika konversi sama dengan aplikasi Flask lama; hanya
lapisan tampilan diganti `pywebview` (jendela native) dan dibungkus `PyInstaller`.

## Aset TIDAK disertakan di repo

Folder `assets/` di-`.gitignore` (berisi data employee sensitif). Sebelum build/run,
taruh file berikut secara lokal di `portable/assets/` (atau di folder induk):

- `DT 26-11-2026.xlsx` — template Excel DT
- `Data_Employee.xlsx` — referensi NIK → nama driver
- `sample_tracking.csv` — opsional, untuk uji coba

Prioritas pencarian: folder di sebelah `.exe` → folder induk → `assets/`.

## Jalankan dari source

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe app_desktop.py
```

## Build `.exe` portable

```powershell
.\build.ps1
```

Hasil: `dist\DT Automation.exe`. Copy ke folder mana pun, klik dua kali.
Hasil konversi disimpan ke `outputs\` di sebelah `.exe`.
