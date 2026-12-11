import asyncio
import io
import json
import math
import os
import re
import subprocess
import sys
import time
from pathlib import Path
from urllib.parse import urljoin

import openpyxl
import pandas as pd
import requests
import streamlit as st
from google import genai
from google.genai import types
from playwright.sync_api import sync_playwright

# Fix event loop Playwright di Windows saat dijalankan lewat Streamlit
if sys.platform == "win32":
    asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

# Deteksi otomatis apakah berjalan di Streamlit Cloud atau lokal
IS_CLOUD = bool(
    os.getenv("STREAMLIT_SHARING_MODE")
    or os.getenv("STREAMLIT_SERVER_HEADLESS")
    or Path("/mount/src").exists()
)

PROFILE_DIR = (
    "/tmp/browser_profile" if IS_CLOUD else os.path.abspath("browser_profile")
)
os.makedirs(PROFILE_DIR, exist_ok=True)


# ==========================================
# FUNGSI BANTUAN
# ==========================================
def buat_browser_context(p, force_headless=None):
    """Membuat context Playwright yang menyesuaikan mode Cloud vs Lokal."""
    headless_mode = IS_CLOUD if force_headless is None else force_headless
    args_chromium = (
        ["--no-sandbox", "--disable-dev-shm-usage"] if IS_CLOUD else []
    )
    return p.chromium.launch_persistent_context(
        user_data_dir=PROFILE_DIR,
        headless=headless_mode,
        args=args_chromium,
    )


def pastikan_chromium_terpasang():
    """Memastikan binary Chromium Playwright tersedia di lingkungan aktif."""
    try:
        subprocess.run(
            [sys.executable, "-m", "playwright", "install", "chromium"],
            check=True,
            capture_output=True,
        )
    except Exception as e:
        st.warning(f"Gagal memeriksa/menginstal Chromium otomatis: {e}")


def baca_excel_dengan_hyperlink(file_upload):
    """Membaca Excel sekaligus mengekstrak URL asli dari sel yang berisi hyperlink."""
    wb = openpyxl.load_workbook(file_upload, data_only=False)
    ws = wb.active

    data = []
    for row in ws.iter_rows():
        baris = []
        for cell in row:
            # 1. Cek hyperlink standar Excel (Ctrl+K)
            if cell.hyperlink and cell.hyperlink.target:
                baris.append(cell.hyperlink.target)
            # 2. Cek rumus =HYPERLINK("https://...", "Link Bts")
            elif isinstance(cell.value, str) and "HYPERLINK(" in cell.value.upper():
                match = re.search(r'HYPERLINK\(\s*"([^"]+)"', cell.value, re.IGNORECASE)
                baris.append(match.group(1) if match else cell.value)
            # 3. Sel biasa
            else:
                baris.append(cell.value)
        data.append(baris)

    if not data:
        return pd.DataFrame()

    headers = [
        str(col).strip() if col is not None else f"Kolom_{i+1}"
        for i, col in enumerate(data[0])
    ]
    df = pd.DataFrame(data[1:], columns=headers)
    return df.dropna(how="all").reset_index(drop=True)


def hitung_jarak_meter(lat1, lon1, lat2, lon2):
    """Menghitung jarak asli antar dua titik koordinat (meter) dengan rumus Haversine."""
    R = 6371000
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = (
        math.sin(dphi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2
    )
    return 2 * R * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def _parse_float_aman(nilai):
    """Mengubah string/angka koordinat (termasuk koma desimal) menjadi float."""
    if nilai is None:
        return None
    teks = str(nilai).strip().replace(",", ".")
    match = re.search(r"-?\d+(?:\.\d+)?", teks)
    if not match:
        return None
    return float(match.group(0))


def baca_koordinat_dari_gambar(
    client,
    image_bytes,
    mime_type="image/jpeg",
    jeda_detik=4.2,
    info_box=None,
    mode_ketat=False,
):
    """Ekstrak Lat & Lon dari gambar dengan prompt anti-typo, temperature=0, & auto-retry 429/503."""
    tambahan = (
        "\nPERHATIAN EKSTRA: Baca SETIAP DIGIT angka koordinat satu per satu dengan sangat teliti. "
        "Jangan lewatkan atau menukar digit yang berulang atau mirip (misalnya 696 jangan dibaca 96, 8 jangan dibaca 3)."
        if mode_ketat
        else ""
    )

    prompt = f"""
    Baca koordinat Latitude (Lintang) dan Longitude (Bujur) dari gambar ini.
    Aturan wajib:
    1. Salin dulu teks angka persis seperti yang tertulis di gambar ke 'teks_lat' dan 'teks_lon' tanpa melewatkan 1 digit pun.
    2. 'Lintang' / 'Lat' / 'L:' adalah Latitude (di Indonesia antara -11 sampai 6).
    3. 'Bujur' / 'Lon' / 'Long' / 'B:' adalah Longitude (di Indonesia antara 95 sampai 141).
    4. Ubah koma desimal menjadi titik pada field 'lat' dan 'lon'.
    5. Jangan sampai tertukar antara lat dan lon.{tambahan}

    Kembalikan HANYA JSON dengan format:
    {{"teks_lat": "<string atau null>", "teks_lon": "<string atau null>", "lat": <float atau null>, "lon": <float atau null>}}
    """

    max_percobaan = 5
    for percobaan in range(max_percobaan):
        if percobaan == 0 and jeda_detik > 0:
            time.sleep(jeda_detik)

        try:
            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=[
                    types.Part.from_bytes(data=image_bytes, mime_type=mime_type),
                    prompt,
                ],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.0,
                ),
            )

            if info_box is not None:
                info_box.empty()

            data = json.loads(response.text)
            lat = _parse_float_aman(data.get("lat"))
            lon = _parse_float_aman(data.get("lon"))

            # Cadangan: ambil dari teks mentah jika field float null
            if lat is None:
                lat = _parse_float_aman(data.get("teks_lat"))
            if lon is None:
                lon = _parse_float_aman(data.get("teks_lon"))

            if lat is not None and lon is not None:
                # Koreksi otomatis jika Lat dan Lon tertukar (wilayah Indonesia)
                if 90 <= lat <= 145 and -12 <= lon <= 7:
                    lat, lon = lon, lat
                return lat, lon
            return None

        except Exception as e:
            err_str = str(e)
            is_rate_limit = "429" in err_str or "RESOURCE_EXHAUSTED" in err_str
            is_server_busy = any(
                kode in err_str
                for kode in ["503", "UNAVAILABLE", "500", "504", "INTERNAL", "high demand"]
            )

            if (is_rate_limit or is_server_busy) and percobaan < max_percobaan - 1:
                if is_rate_limit:
                    match = re.search(r"retry in (\d+)", err_str, re.IGNORECASE)
                    tunggu = int(match.group(1)) + 3 if match else 60
                    alasan = "Limit API tercapai (429)"
                else:
                    # Jeda bertahap: 10s, 20s, 30s, 40s saat server sibuk (503)
                    tunggu = 10 * (percobaan + 1)
                    alasan = (
                        f"Server Gemini sibuk (503), percobaan ulang "
                        f"{percobaan + 1}/{max_percobaan - 1}"
                    )

                if info_box is not None:
                    info_box.warning(
                        f"{alasan}. Menunggu {tunggu} detik lalu lanjut otomatis..."
                    )
                time.sleep(tunggu)
                continue
            raise e

    return None


def ambil_url_gambar_di_baris(page, baris):
    """Mengambil semua URL gambar (resolusi penuh jika dibungkus tag <a>) dalam satu baris."""
    urls = []
    links = baris.locator("a:has(img)")
    if links.count() > 0:
        for i in range(links.count()):
            href = links.nth(i).get_attribute("href")
            if href and not href.startswith("javascript:"):
                urls.append(urljoin(page.url, href))
    if not urls:
        imgs = baris.locator("img")
        for i in range(imgs.count()):
            src = imgs.nth(i).get_attribute("src")
            if src:
                urls.append(urljoin(page.url, src))
    return urls


def ambil_koordinat_baris(
    client,
    page,
    nomor_poin,
    cek_dari_kanan=False,
    jeda_detik=4.2,
    info_box=None,
    mode_ketat=False,
):
    """
    Mencari baris di tabel utama PM BTS (Approval TA), unduh foto pakai requests,
    lalu mengembalikan (coord, image_bytes, mime_type) agar bisa di-double-check tanpa unduh ulang.
    """
    tabel_aktif = page.locator("table >> visible=true").filter(has_text="Approval TA").first
    baris = tabel_aktif.locator("tbody tr").filter(
        has=page.locator("td:nth-child(2)", has_text=re.compile(f"^\\s*{nomor_poin}\\s*$"))
    ).first

    if baris.count() == 0:
        st.warning(f"Baris poin {nomor_poin} tidak ditemukan di tabel.")
        return None, None, None

    urls = ambil_url_gambar_di_baris(page, baris)
    if not urls:
        st.warning(f"Gambar di poin {nomor_poin} tidak ditemukan.")
        return None, None, None

    if cek_dari_kanan:
        urls = list(reversed(urls))  # Poin 7: prioritaskan foto sebelah kanan dulu

    for img_url in urls:
        try:
            # 1. Unduh pakai requests (stabil & tidak mudah timeout di storage.googleapis.com)
            res = requests.get(img_url, timeout=30)
            if res.status_code == 200:
                image_bytes = res.content
                content_type = res.headers.get("content-type", "image/jpeg").split(";")[0]
            else:
                # 2. Cadangan pakai Playwright jika foto butuh cookies login
                response = page.request.get(img_url, timeout=60000)
                if response.status != 200:
                    st.warning(
                        f"Gagal download foto poin {nomor_poin} (HTTP {response.status})"
                    )
                    continue
                image_bytes = response.body()
                content_type = response.headers.get("content-type", "image/jpeg").split(";")[0]

            if not content_type.startswith("image/"):
                content_type = "image/jpeg"

            coord = baca_koordinat_dari_gambar(
                client,
                image_bytes,
                mime_type=content_type,
                jeda_detik=jeda_detik,
                info_box=info_box,
                mode_ketat=mode_ketat,
            )
            if coord:
                return coord, image_bytes, content_type
        except Exception as e:
            st.error(f"Error baca foto poin {nomor_poin}: {e}")
            continue
    return None, None, None


def aksi_approval_web(page, status_hasil, auto_submit=False):
    """Menjalankan aksi centang, isi alasan reject (jika REJECT), dan submit di web."""
    tabel_aktif = page.locator("table >> visible=true").filter(has_text="Approval TA").first

    if status_hasil == "APPROVE":
        # Centang checkbox paling atas (header tabel) agar semua poin tercentang
        checkbox_all = tabel_aktif.locator("thead input[type='checkbox']").first
        if checkbox_all.count() > 0:
            checkbox_all.check()

    elif status_hasil == "REJECT":
        # Fokus ke baris poin 7
        baris_7 = tabel_aktif.locator("tbody tr").filter(
            has=page.locator("td:nth-child(2)", has_text=re.compile(r"^\s*7\s*$"))
        ).first

        if baris_7.count() == 0:
            return

        # 1. Centang checkbox baris 7
        baris_7.locator("input[type='checkbox']").first.check()

        # 2. Pilih alasan "Titik test tidak dilokasi site"
        kotak_status = baris_7.locator(
            ".select2-selection, input[placeholder*='Select reason']"
        ).first
        kotak_status.click()
        page.locator(
            ".select2-results__option", has_text="Titik test tidak dilokasi site"
        ).first.click()

    else:
        # Jika status CEK MANUAL, jangan klik apa pun di web
        return

    # 3. Klik Confirm Submit Selected & popup SweetAlert2 "Ya, lanjutkan"
    if auto_submit:
        page.locator("text=Confirm Submit Selected >> visible=true").first.click()

        tombol_ya = page.locator("button.swal2-confirm, button:has-text('Ya, lanjutkan')").first
        tombol_ya.wait_for(state="visible", timeout=5000)
        tombol_ya.click()

        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(1500)

        # Tutup popup sukses jika muncul tombol "OK"
        tombol_ok = page.locator("button.swal2-confirm:has-text('OK')")
        if tombol_ok.is_visible():
            tombol_ok.click()


# ==========================================
# TAMPILAN STREAMLIT
# ==========================================
st.set_page_config(page_title="Automasi Review PM BTS", layout="wide")
st.title("Automasi Review PM BTS")

# Sidebar Pengaturan
with st.sidebar:
    st.header("Pengaturan")
    api_key = st.text_input(
        "Gemini API Key",
        type="password",
        help="Ambil gratis di aistudio.google.com",
    )
    batas_jarak = st.number_input(
        "Batas Toleransi Jarak (meter)",
        min_value=10,
        max_value=5000,
        value=200,
        step=10,
    )
    jeda_api = st.number_input(
        "Jeda Antar Foto (detik)",
        min_value=0.0,
        max_value=30.0,
        value=4.2,
        step=0.5,
        help="4.2 detik menjaga kecepatan di bawah 15 request/menit (Free Tier).",
    )
    aktif_double_check = st.checkbox(
        "Auto Double-Check jika jarak > batas",
        value=True,
        help="Membaca ulang foto yang melenceng untuk mencegah typo 1 digit OCR.",
    )
    auto_submit = st.checkbox("Auto Submit (Confirm & Ya, lanjutkan)", value=False)
    st.caption("Hasil sementara otomatis tersimpan di 'autosave_hasil_review.xlsx'.")

# Upload Excel
uploaded_file = st.file_uploader("Upload Excel Site List (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    df = baca_excel_dengan_hyperlink(uploaded_file)
    total_semua = len(df)
    st.write(f"Total baris ditemukan: **{total_semua}**")
    st.dataframe(df.head(5), use_container_width=True)

    # Otomatis pilih kolom yang mengandung kata "link"
    daftar_kolom = df.columns.tolist()
    default_idx = next(
        (i for i, col in enumerate(daftar_kolom) if "link" in col.lower()), 0
    )
    kolom_link = st.selectbox(
        "Pilih Kolom Link BTS", options=daftar_kolom, index=default_idx
    )

    # Pilih rentang baris agar bisa lanjut dari baris tertentu
    r_col1, r_col2 = st.columns(2)
    with r_col1:
        mulai_baris = st.number_input(
            "Mulai dari baris ke-", min_value=1, max_value=total_semua, value=1
        )
    with r_col2:
        sampai_baris = st.number_input(
            "Sampai baris ke-", min_value=1, max_value=total_semua, value=total_semua
        )

    col1, col2 = st.columns(2)

    # TAHAP 1: LOGIN SEKALI
    with col1:
        if IS_CLOUD:
            st.info(
                "Mode Cloud aktif: jendela login browser interaktif tidak bisa dibuka langsung di cloud. "
                "Jalankan skrip ini secara lokal di PC untuk login & menyimpan profil sesi."
            )
        elif st.button("1. Buka Browser untuk Login", use_container_width=True):
            valid_urls = [
                str(u).strip()
                for u in df[kolom_link].dropna().tolist()
                if str(u).strip().lower().startswith("http")
            ]
            if not valid_urls:
                st.error(f"Tidak ditemukan URL (http/https) pada kolom '{kolom_link}'.")
            else:
                first_url = valid_urls[0]
                with st.spinner(
                    "Browser terbuka... Silakan login, lalu TUTUP jendela browser jika sudah berhasil masuk."
                ):
                    with sync_playwright() as p:
                        context = buat_browser_context(p, force_headless=False)
                        page = context.pages[0] if context.pages else context.new_page()
                        page.goto(first_url)
                        try:
                            context.wait_for_event("close", timeout=0)
                        except Exception:
                            pass
                st.success("Sesi login tersimpan! Sekarang klik tombol '2. Mulai Review PM'.")

    # TAHAP 2: JALANKAN AUTOMASI
    with col2:
        mulai = st.button("2. Mulai Review PM", type="primary", use_container_width=True)

    if mulai:
        if not api_key:
            st.error("Masukkan Gemini API Key di sidebar sebelah kiri terlebih dahulu.")
        elif mulai_baris > sampai_baris:
            st.error("'Mulai dari baris ke-' tidak boleh lebih besar dari 'Sampai baris ke-'.")
        else:
            df_target = df.iloc[mulai_baris - 1 : sampai_baris].copy().reset_index(drop=True)
            total = len(df_target)

            client = genai.Client(api_key=api_key)
            progress_bar = st.progress(0)
            status_text = st.empty()
            rate_limit_box = st.empty()
            tabel_hasil = st.empty()

            hasil_status, hasil_catatan = [], []
            list_c2, list_c4, list_c7 = [], [], []

            pastikan_chromium_terpasang()
            with sync_playwright() as p:
                context = buat_browser_context(p)
                page = context.pages[0] if context.pages else context.new_page()

                for idx, row in df_target.iterrows():
                    nomor_asli = mulai_baris + idx
                    url = str(row[kolom_link]).strip()
                    status_text.info(
                        f"[{idx + 1}/{total}] (Baris #{nomor_asli}) Memproses: {url}"
                    )

                    val_c2, val_c4, val_c7 = "-", "-", "-"
                    val_status, val_catatan = "ERROR", ""

                    if not url.lower().startswith("http"):
                        val_status = "SKIP"
                        val_catatan = f"Bukan URL (terbaca: {url})"
                    else:
                        try:
                            page.goto(url, wait_until="networkidle")

                            # Klik tab "A. PERANGKAT BTS" yang terlihat (abaikan d-sm-none)
                            tab_bts = page.locator("text=A. PERANGKAT BTS >> visible=true").first
                            tab_bts.wait_for(state="visible", timeout=10000)
                            tab_bts.click()

                            # Tunggu tabel utama PM BTS (Approval TA) muncul
                            page.locator("table >> visible=true").filter(
                                has_text="Approval TA"
                            ).first.wait_for(state="visible", timeout=10000)

                            c2, img2, mime2 = ambil_koordinat_baris(
                                client, page, 2, jeda_detik=jeda_api, info_box=rate_limit_box
                            )
                            c4, img4, mime4 = ambil_koordinat_baris(
                                client, page, 4, jeda_detik=jeda_api, info_box=rate_limit_box
                            )
                            c7, img7, mime7 = ambil_koordinat_baris(
                                client,
                                page,
                                7,
                                cek_dari_kanan=True,
                                jeda_detik=jeda_api,
                                info_box=rate_limit_box,
                            )

                            if not (c2 and c4 and c7):
                                val_c2, val_c4, val_c7 = str(c2), str(c4), str(c7)
                                val_status = "CEK MANUAL"
                                val_catatan = "Salah satu koordinat tidak terbaca"
                            else:
                                j_2_4 = hitung_jarak_meter(*c2, *c4)
                                j_2_7 = hitung_jarak_meter(*c2, *c7)
                                j_4_7 = hitung_jarak_meter(*c4, *c7)
                                info_recheck = ""

                                # Auto Double-Check jika ada jarak yang melebihi batas
                                if aktif_double_check and (
                                    j_2_4 > batas_jarak or j_2_7 > batas_jarak
                                ):
                                    if j_2_4 > batas_jarak and j_2_7 <= batas_jarak and img4:
                                        # Poin 2 & 7 cocok, kemungkinan Poin 4 typo -> cek ulang Poin 4
                                        c4_baru = baca_koordinat_dari_gambar(
                                            client, img4, mime4, jeda_api, rate_limit_box, mode_ketat=True
                                        )
                                        if c4_baru:
                                            c4 = c4_baru
                                            info_recheck = " [Re-check P4]"

                                    elif j_2_7 > batas_jarak and j_2_4 <= batas_jarak and img7:
                                        # Poin 2 & 4 cocok, kemungkinan Poin 7 typo -> cek ulang Poin 7
                                        c7_baru = baca_koordinat_dari_gambar(
                                            client, img7, mime7, jeda_api, rate_limit_box, mode_ketat=True
                                        )
                                        if c7_baru:
                                            c7 = c7_baru
                                            info_recheck = " [Re-check P7]"

                                    elif j_4_7 <= batas_jarak and img2:
                                        # Poin 4 & 7 cocok, kemungkinan Poin 2 typo -> cek ulang Poin 2
                                        c2_baru = baca_koordinat_dari_gambar(
                                            client, img2, mime2, jeda_api, rate_limit_box, mode_ketat=True
                                        )
                                        if c2_baru:
                                            c2 = c2_baru
                                            info_recheck = " [Re-check P2]"

                                    else:
                                        # Semua berbeda -> cek ulang Poin 4 & Poin 7
                                        if img4:
                                            c4_baru = baca_koordinat_dari_gambar(
                                                client, img4, mime4, jeda_api, rate_limit_box, mode_ketat=True
                                            )
                                            if c4_baru:
                                                c4 = c4_baru
                                        if img7:
                                            c7_baru = baca_koordinat_dari_gambar(
                                                client, img7, mime7, jeda_api, rate_limit_box, mode_ketat=True
                                            )
                                            if c7_baru:
                                                c7 = c7_baru
                                        info_recheck = " [Re-check P4&P7]"

                                    # Hitung ulang jarak setelah double-check
                                    j_2_4 = hitung_jarak_meter(*c2, *c4)
                                    j_2_7 = hitung_jarak_meter(*c2, *c7)
                                    j_4_7 = hitung_jarak_meter(*c4, *c7)

                                val_c2, val_c4, val_c7 = str(c2), str(c4), str(c7)

                                # Keputusan final yang aman
                                if j_2_4 <= batas_jarak and j_2_7 <= batas_jarak:
                                    status = "APPROVE"
                                    aksi_approval_web(page, status, auto_submit=auto_submit)
                                elif j_2_7 <= batas_jarak and j_2_4 > batas_jarak:
                                    # Poin 7 aman, hanya Poin 4 berbeda -> jangan reject Poin 7
                                    status = "CEK MANUAL (Poin 4)"
                                elif j_4_7 <= batas_jarak and j_2_4 > batas_jarak and j_2_7 > batas_jarak:
                                    # Poin 4 & 7 sama, hanya Poin 2 berbeda -> jangan reject Poin 7
                                    status = "CEK MANUAL (Poin 2)"
                                else:
                                    # Poin 7 benar-benar di luar lokasi site
                                    status = "REJECT"
                                    aksi_approval_web(page, status, auto_submit=auto_submit)

                                val_status = status
                                val_catatan = (
                                    f"Jarak 2-4: {j_2_4:.1f}m | Jarak 2-7: {j_2_7:.1f}m{info_recheck}"
                                )

                        except Exception as e:
                            val_status = "ERROR"
                            val_catatan = str(e)

                    list_c2.append(val_c2)
                    list_c4.append(val_c4)
                    list_c7.append(val_c7)
                    hasil_status.append(val_status)
                    hasil_catatan.append(val_catatan)

                    progress_bar.progress((idx + 1) / total)

                    # Update preview & simpan backup Excel tiap selesai 1 baris
                    df_live = df_target.iloc[: idx + 1].copy()
                    df_live["Coord Poin 2"] = list_c2
                    df_live["Coord Poin 4"] = list_c4
                    df_live["Coord Poin 7"] = list_c7
                    df_live["Status Review"] = hasil_status
                    df_live["Detail Jarak"] = hasil_catatan
                    tabel_hasil.dataframe(df_live, use_container_width=True)

                    try:
                        df_live.to_excel("autosave_hasil_review.xlsx", index=False)
                    except Exception:
                        pass

                context.close()

            status_text.success("Proses review selesai!")

            df_final = df_target.copy()
            df_final["Coord Poin 2"] = list_c2
            df_final["Coord Poin 4"] = list_c4
            df_final["Coord Poin 7"] = list_c7
            df_final["Status Review"] = hasil_status
            df_final["Detail Jarak"] = hasil_catatan

            buffer = io.BytesIO()
            df_final.to_excel(buffer, index=False)
            st.download_button(
                label="Download Hasil Review (.xlsx)",
                data=buffer.getvalue(),
                file_name=f"hasil_review_pm_{mulai_baris}_sd_{sampai_baris}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
