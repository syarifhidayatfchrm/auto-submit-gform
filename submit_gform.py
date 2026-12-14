"""
Kirim kode skrining dari file Excel ke Google Form secara otomatis (Playwright).

Konfigurasi dibaca dari environment variable (lihat .env.example / README):
  GFORM_URL     : link Google Form (viewform)
  NAMA_PETUGAS  : teks pilihan radio yang ingin dipilih di form
  EXCEL_PATH    : (opsional) path file Excel, default data_skrining.xlsx
"""
import asyncio
import os
import sys
from datetime import datetime

import openpyxl
from playwright.async_api import async_playwright

# ─ Konfigurasi ─
EXCEL_PATH = os.environ.get("EXCEL_PATH", "data_skrining.xlsx")
GFORM_URL = os.environ.get("GFORM_URL", "")
NAMA_PETUGAS = os.environ.get("NAMA_PETUGAS", "")

# Indeks kolom (mulai dari 0) di file Excel
COL_NO = 0
COL_NIK = 1
COL_NO_SKRINING = 6
COL_STATUS_GFORM = 8
HEADER_STATUS_GFORM = "Status Gform"

KATA_SUKSES = [
    "respons anda telah dicatat",
    "your response has been recorded",
]


def mask_nik(nik):
    """Samarkan NIK di log supaya tidak tampil penuh di terminal."""
    s = str(nik or "")
    return "*" * max(len(s) - 4, 0) + s[-4:]


async def pilih_petugas(page):
    label = await page.query_selector(f"label:has-text('{NAMA_PETUGAS}')")
    if label:
        await label.click()
        return True
    for radio in await page.query_selector_all("input[type='radio']"):
        val = await radio.get_attribute("value")
        if val and NAMA_PETUGAS in val:
            await radio.click()
            return True
    return False


async def submit_satu(page, no_skrining):
    await page.goto(GFORM_URL)
    await page.wait_for_load_state("networkidle")
    await page.wait_for_timeout(1500)

    try:
        if not await pilih_petugas(page):
            print("  ✗ Pilihan nama petugas tidak ditemukan di form")
            return False
    except Exception as e:
        print(f"  ✗ Gagal pilih nama: {e}")
        return False

    try:
        input_field = await page.query_selector("input[type='text']")
        if not input_field:
            print("  ✗ Input field tidak ditemukan")
            return False
        await input_field.fill(str(no_skrining))
    except Exception as e:
        print(f"  ✗ Gagal isi nomor: {e}")
        return False

    try:
        submit_btn = await page.query_selector(
            "div[role='button']:has-text('Kirim'), "
            "div[role='button']:has-text('Submit'), "
            "input[type='submit']"
        )
        if not submit_btn:
            print("  ✗ Tombol submit tidak ditemukan")
            return False

        await submit_btn.click()
        await page.wait_for_timeout(2000)
        content = (await page.content()).lower()
        if any(k in content for k in KATA_SUKSES):
            print(f"  ✓ Submit berhasil: {no_skrining}")
            return True

        # Tidak ada konfirmasi -> jangan ditandai terkirim, biar bisa dicoba lagi
        print(f"  ✗ Tidak ada konfirmasi dari form: {no_skrining}")
        return False
    except Exception as e:
        print(f"  ✗ Gagal submit: {e}")
        return False


def baca_data(ws):
    """Pisahkan baris yang siap dikirim dan yang dilewati."""
    siap, dilewati = [], []
    for row in ws.iter_rows(min_row=2, values_only=False):
        no = row[COL_NO].value
        if not no:
            continue
        if row[COL_STATUS_GFORM].value == "Terkirim":
            continue

        kode = row[COL_NO_SKRINING].value
        if not kode:
            dilewati.append((no, row[COL_NIK].value, "Tidak ada No Skrining"))
            continue
        try:
            kode = str(int(float(kode)))
        except (ValueError, TypeError):
            dilewati.append((no, row[COL_NIK].value, f"No Skrining tidak valid: {kode}"))
            continue
        siap.append((no, row[COL_NIK].value, kode, row[COL_STATUS_GFORM]))
    return siap, dilewati


async def main():
    if not GFORM_URL or not NAMA_PETUGAS:
        sys.exit("GFORM_URL dan NAMA_PETUGAS belum diatur. Lihat README.md.")

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active

    if ws.cell(row=1, column=COL_STATUS_GFORM + 1).value != HEADER_STATUS_GFORM:
        ws.cell(row=1, column=COL_STATUS_GFORM + 1).value = HEADER_STATUS_GFORM

    data, dilewati = baca_data(ws)

    print(f"\n{'=' * 55}\n  RINGKASAN DATA\n{'=' * 55}")
    print(f"   Siap disubmit      : {len(data)} orang")
    print(f"   Dilewati (masalah) : {len(dilewati)} orang")
    for no, nik, alasan in dilewati:
        print(f"    Baris {no} | NIK: {mask_nik(nik)} → {alasan}")

    if not data:
        print("\n  Tidak ada data baru yang perlu disubmit!")
        return

    if input("\n  Lanjut submit? (y/n): ").strip().lower() != "y":
        print("  Dibatalkan.")
        return

    berhasil, gagal = [], []

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False, slow_mo=700)
        page = await browser.new_page()

        for i, (no, nik, kode, cell_status) in enumerate(data, 1):
            print(f"\n[{i}/{len(data)}] Baris {no} | NIK: {mask_nik(nik)} | No: {kode}")
            if await submit_satu(page, kode):
                cell_status.value = "Terkirim"
                wb.save(EXCEL_PATH)  # simpan tiap berhasil, aman kalau script terhenti
                berhasil.append((no, nik, kode))
            else:
                gagal.append((no, nik, kode))
            await page.wait_for_timeout(2500)

        await browser.close()

    waktu = datetime.now().strftime("%d/%m/%Y %H:%M")
    print(f"\n{'=' * 55}\n  LAPORAN AKHIR — {waktu}\n{'=' * 55}")
    print(f"  Berhasil : {len(berhasil)}")
    print(f"  Gagal    : {len(gagal)}")
    print(f"  Dilewati : {len(dilewati)}")
    for no, nik, kode in gagal:
        print(f"    Gagal  → Baris {no} | NIK: {mask_nik(nik)} | No: {kode}")
    print("\n Selesai!")


if __name__ == "__main__":
    asyncio.run(main())