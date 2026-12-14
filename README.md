# gform-autosubmit

Script Python + Playwright untuk mengirim banyak kode dari file Excel ke Google Form secara otomatis. Dibuat untuk menggantikan input manual satu per satu (sekitar 100 data) yang makan waktu berjam-jam.

## Cara kerja
1. Membaca file Excel (`data_skrining.xlsx`), mengambil baris yang punya kode dan belum berstatus `Terkirim`.
2. Menampilkan ringkasan (siap kirim / dilewati) dan meminta konfirmasi.
3. Membuka browser, memilih nama petugas, mengisi kode, lalu menekan Kirim.
4. Hanya menandai `Terkirim` jika Google Form menampilkan konfirmasi. Status disimpan ke Excel setiap kali berhasil, jadi aman kalau script berhenti di tengah jalan dan bisa dilanjutkan.
5. NIK disamarkan di log terminal.

## Instalasi
```bash
pip install -r requirements.txt
playwright install chromium
```

## Konfigurasi
Salin `.env.example`, isi nilainya, lalu atur sebagai environment variable.

Linux/macOS:
```bash
export GFORM_URL="https://docs.google.com/forms/d/e/FORM_ID_ANDA/viewform"
export NAMA_PETUGAS="Nama Petugas Contoh"
```
Windows (PowerShell):
```powershell
$env:GFORM_URL="https://docs.google.com/forms/d/e/FORM_ID_ANDA/viewform"
$env:NAMA_PETUGAS="Nama Petugas Contoh"
```

## Format Excel
Baris 1 adalah header. Kolom yang dipakai:

| Kolom | Isi |
|-------|-----|
| A | Nomor urut |
| B | NIK |
| G | Kode / No Skrining |
| H | Status skrining |
| I | Status Gform (diisi otomatis oleh script) |

Contoh data dummy:

| No | NIK | ... | No Skrining | Status | Status Gform |
|----|-----|-----|-------------|--------|--------------|
| 1 | 0000000000000001 | ... | 1234567890123 | Selesai | |

## Menjalankan
```bash
python submit_gform.py
```

## Catatan
- File Excel berisi data pribadi dan **tidak boleh** di-commit (sudah ada di `.gitignore`).
- Pastikan kode yang dikirim berasal dari pengisian survei asli oleh masing-masing orang.