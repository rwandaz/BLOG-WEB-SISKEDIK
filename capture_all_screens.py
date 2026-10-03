import time
import os
from pathlib import Path
from playwright.sync_api import sync_playwright

output_dir = Path(r"R:\RWD\DRONE\PROJECT APP DRONE\BLOG-WEB-SISKEDIK\screenshots")
output_dir.mkdir(parents=True, exist_ok=True)

def safe_navigate_and_screenshot(page, url, filename, wait_time=2):
    print(f"[*] Navigating to {url} -> {filename}...")
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=12000)
    except Exception as e:
        print(f"    Notice on goto {url}: {e}")
    time.sleep(wait_time)
    dest = output_dir / filename
    page.screenshot(path=str(dest))
    print(f"    Saved: {filename} ({os.path.getsize(dest)} bytes)")

with sync_playwright() as p:
    browser = p.chromium.launch(
        channel="msedge",
        headless=True,
        args=["--use-fake-ui-for-media-stream", "--use-fake-device-for-media-stream"]
    )
    
    # 1. Desktop Context
    context = browser.new_context(
        viewport={"width": 1400, "height": 900},
        device_scale_factor=1.5,
        permissions=["camera", "microphone"]
    )
    page = context.new_page()

    # Capture Login Page
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/auth/login", "01_login_administrator.png", wait_time=1.5)

    # Perform Login
    print("[*] Logging in as admin...")
    page.fill("#username", "admin")
    page.fill("#password", "admin123")
    page.click("button[type='submit']")
    try:
        page.wait_for_load_state("domcontentloaded", timeout=8000)
    except Exception:
        pass
    time.sleep(2)

    # 2. Dashboard
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/", "02_dashboard_statistik.png", wait_time=2.5)

    # 3. Presensi Wajah
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/kehadiran/scan", "03_presensi_wajah_ai.png", wait_time=3)

    # 4. Rekapitulasi
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/rekap/", "04_rekapitulasi_terpadu.png", wait_time=2)

    # 5. Portal Jaringan
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/portal/jaringan", "05_portal_jaringan_wifi.png", wait_time=2)

    # 6. WhatsApp Gateway
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/whatsapp/", "06_whatsapp_gateway.png", wait_time=2)

    # 7. Peserta Didik
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/peserta-didik/", "07_peserta_didik.png", wait_time=2)

    # 8. Data Guru
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/guru/", "08_data_guru.png", wait_time=2)

    # 9. Profil Sekolah & Kop Surat
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/sekolah/", "09_identitas_sekolah_kop.png", wait_time=2)

    # 10. Registrasi Wajah
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/face-register/", "10_registrasi_wajah.png", wait_time=2)

    # 11. Presensi Manual
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/kehadiran/manual", "11_presensi_manual.png", wait_time=2)

    # 12. Manajemen Kelas
    safe_navigate_and_screenshot(page, "http://127.0.0.1:5000/kelas/", "12_manajemen_kelas.png", wait_time=2)

    # 13. Mobile Portal View (HP)
    print("[*] Creating mobile viewport context...")
    mobile_context = browser.new_context(
        viewport={"width": 412, "height": 915},
        device_scale_factor=2,
        is_mobile=True,
        has_touch=True
    )
    mobile_page = mobile_context.new_page()
    safe_navigate_and_screenshot(mobile_page, "http://127.0.0.1:5000/portal/", "13_portal_mobile_menu.png", wait_time=2)
    safe_navigate_and_screenshot(mobile_page, "http://127.0.0.1:5000/portal/siswa", "14_portal_siswa_mobile.png", wait_time=1.5)

    browser.close()
    print("[SUCCESS] All 14 screenshots captured successfully!")
