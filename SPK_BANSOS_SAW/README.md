# SPK BANSOS SAW - PySide6

## Kebutuhan
- Windows 10/11
- Python 3.10+
- XAMPP (MySQL/MariaDB aktif)
- Visual Studio Code (opsional)

## Menjalankan
1. Ekstrak folder proyek.
2. Jalankan XAMPP Control Panel, lalu Start pada MySQL.
3. Buka folder proyek di VS Code.
4. Buka Terminal dan jalankan:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -r requirements.txt
python main.py
```

Aplikasi akan membuat database `spk_bansos_saw` dan tabel secara otomatis jika akun MySQL memiliki izin CREATE DATABASE/TABLE.

## Konfigurasi MySQL XAMPP
Default:
- host: 127.0.0.1
- port: 3306
- user: root
- password: kosong
- database: spk_bansos_saw

Jika konfigurasi berbeda, atur variabel lingkungan:
- `BANSOS_DB_HOST`
- `BANSOS_DB_PORT`
- `BANSOS_DB_USER`
- `BANSOS_DB_PASSWORD`
- `BANSOS_DB_NAME`

Atau ubah `DB_CONFIG` pada bagian atas `main.py`.

## Administrator pertama
Setelah MySQL aktif dan dependency terpasang, jalankan di terminal:

```powershell
python main.py --create-admin
```

Isi nama, username, email, dan password. Registrasi dari halaman login hanya membuat akun operator.

## Menjalankan aplikasi
```powershell
python main.py
```

## Membuat EXE
```powershell
pip install pyinstaller
pyinstaller --noconfirm --onefile --windowed --name SPK_BANSOS main.py
```
File hasil berada di `dist\SPK_BANSOS.exe`. Aplikasi tetap membutuhkan MySQL XAMPP yang aktif.

## Catatan
- Aplikasi ini desktop native PySide6, bukan website/browser.
- Nilai skala dan bobot awal merupakan konfigurasi contoh yang dapat diubah administrator, bukan ketentuan resmi pemerintah.
- Rekomendasi SAW merupakan alat bantu keputusan dan perlu diverifikasi petugas.
- Uji integrasi MySQL dan uji GUI Windows tetap perlu dilakukan pada komputer pengguna sebelum digunakan secara operasional.
