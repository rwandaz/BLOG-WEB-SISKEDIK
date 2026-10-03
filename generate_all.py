import os
import base64
from pathlib import Path
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

base_dir = Path(r"R:\RWD\DRONE\PROJECT APP DRONE\BLOG-WEB-SISKEDIK")
opt_dir = base_dir / "screenshots_optimized"

print("[*] Loading optimized screenshots and converting to base64...")
b64_imgs = {}
files_map = {
    "dashboard": "02_dashboard_statistik.webp",
    "presensi_wajah": "03_presensi_wajah_ai.webp",
    "rekapitulasi": "04_rekapitulasi_terpadu.webp",
    "portal_jaringan": "05_portal_jaringan_wifi.webp",
    "whatsapp": "06_whatsapp_gateway.webp",
    "peserta_didik": "07_peserta_didik.webp",
    "guru": "08_data_guru.webp",
    "sekolah": "09_identitas_sekolah_kop.webp",
    "face_reg": "10_registrasi_wajah.webp",
    "presensi_manual": "11_presensi_manual.webp",
    "kelas": "12_manajemen_kelas.webp",
    "portal_mobile": "13_portal_mobile_menu.webp",
    "portal_siswa": "14_portal_siswa_mobile.webp",
    "login": "01_login_administrator.webp",
}

for key, fname in files_map.items():
    fpath = opt_dir / fname
    if fpath.exists():
        with open(fpath, "rb") as f:
            b64_imgs[key] = f"data:image/webp;base64,{base64.b64encode(f.read()).decode('utf-8')}"
    else:
        b64_imgs[key] = ""

print(f"Loaded {len(b64_imgs)} screenshot data URIs.")

# Common Constants
DOWNLOAD_URL = "https://drive.google.com/drive/u/2/folders/1RkvbZrZ2OLClUFHLDL6i8LXn4B_-1Sv7"
WHATSAPP_NUMBER = "6285175009498"
WHATSAPP_DISPLAY = "0851-7500-9498"
BLOG_URL = "https://siskedik.blogspot.com"
REF_BLOG_URL = "https://wandroneplg.blogspot.com"

# ==============================================================================
# 1. BUILD REVIEW HTML & BLOGGER XML
# ==============================================================================

def get_page_content(is_xml=False):
    # XML encoding rules
    amp = "&amp;" if is_xml else "&"
    wa_order_url = f"https://api.whatsapp.com/send?phone={WHATSAPP_NUMBER}{amp}text=Halo%20WanDrone%20APP%2C%20saya%20tertarik%20dengan%20Aplikasi%20SISKEDIK%20untuk%20sekolah%20kami.%20Boleh%20minta%20info%20lebih%20lanjut%3F"
    wa_demo_url = f"https://api.whatsapp.com/send?phone={WHATSAPP_NUMBER}{amp}text=Halo%20WanDrone%20APP%2C%20saya%20ingin%20konsultasi%20implementasi%20SISKEDIK%20di%20sekolah%20saya."

    # Image source resolver
    def img_src(k, local_fname):
        if is_xml:
            # in XML we use embedded base64 data URI so Blogger displays it anywhere immediately
            return b64_imgs.get(k, f"./screenshots_optimized/{local_fname}")
        else:
            return f"./screenshots_optimized/{local_fname}"

    return f"""
<!-- STICKY HEADER / NAVIGATION -->
<header class='fixed top-0 left-0 right-0 z-50 transition-all duration-300 glass-nav-light' id='main-header'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='flex items-center justify-between h-16 sm:h-20'>
      <!-- Brand Logo & Name -->
      <a class='flex items-center gap-3 group' href='#'>
        <div class='w-10 h-10 sm:w-12 sm:h-12 rounded-2xl bg-gradient-to-tr from-sky-600 via-cyan-600 to-sky-500 flex items-center justify-center text-white shadow-md shadow-sky-600/25 group-hover:scale-105 transition-transform'>
          <i class='fa-solid fa-graduation-cap text-lg sm:text-2xl'></i>
        </div>
        <div class='flex flex-col'>
          <span class='font-heading text-lg sm:text-2xl font-black tracking-tight text-slate-900 leading-none group-hover:text-sky-600 transition-colors'>
            SISKEDIK <span class='text-sky-600 font-extrabold'>APP</span>
          </span>
          <span class='text-[10px] sm:text-xs font-mono text-slate-500 tracking-wider uppercase mt-0.5'>
            by WanDrone APP
          </span>
        </div>
      </a>

      <!-- Desktop Navigation Links -->
      <nav class='hidden lg:flex items-center gap-7 font-medium text-sm text-slate-600'>
        <a class='hover:text-sky-600 transition-colors' href='#fitur'>Fitur Unggulan</a>
        <a class='hover:text-sky-600 transition-colors' href='#showcase'>Tampilan Aplikasi</a>
        <a class='hover:text-sky-600 transition-colors' href='#cara-kerja'>Cara Kerja</a>
        <a class='hover:text-sky-600 transition-colors' href='#jenjang'>Jenjang Sekolah</a>
        <a class='hover:text-sky-600 transition-colors' href='#download'>Download</a>
        <a class='hover:text-sky-600 transition-colors' href='#faq'>FAQ</a>
      </nav>

      <!-- Header CTA Actions -->
      <div class='hidden sm:flex items-center gap-3'>
        <a class='inline-flex items-center gap-2 px-4 py-2.5 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-xs sm:text-sm border border-slate-300/80 transition-all' href='{DOWNLOAD_URL}' target='_blank'>
          <i class='fa-brands fa-google-drive text-amber-500 text-base'></i>
          <span>Unduh Gratis</span>
        </a>
        <a class='inline-flex items-center gap-2 px-5 py-2.5 rounded-full bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs sm:text-sm shadow-md shadow-emerald-600/20 hover:shadow-lg transition-all active:scale-95' href='{wa_order_url}' target='_blank'>
          <i class='fa-brands fa-whatsapp text-base'></i>
          <span>Pesan Sekarang</span>
        </a>
      </div>

      <!-- Mobile Hamburger Button -->
      <div class='flex lg:hidden items-center'>
        <button aria-label='Toggle Navigation Menu' class='p-2.5 rounded-xl text-slate-700 hover:bg-slate-100 focus:outline-none' id='menu-toggle'>
          <i class='fa-solid fa-bars text-xl'></i>
        </button>
      </div>
    </div>
  </div>

  <!-- Mobile Drawer Menu -->
  <div class='hidden lg:hidden bg-white border-b border-slate-200 px-4 pt-3 pb-6 space-y-3 shadow-xl' id='mobile-menu'>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#fitur'>Fitur Unggulan</a>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#showcase'>Tampilan Nyata Aplikasi</a>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#cara-kerja'>Alur &amp; Cara Kerja</a>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#jenjang'>Jenjang PAUD s.d SMA</a>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#download'>Link Download Resmi</a>
    <a class='mobile-nav-link block py-2 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#faq'>FAQ &amp; Tanya Jawab</a>
    <div class='pt-2 space-y-2'>
      <a class='w-full py-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-sm text-center flex items-center justify-center gap-2 border border-slate-300' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-lg'></i>
        <span>Download Aplikasi (Google Drive)</span>
      </a>
      <a class='w-full py-3 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm text-center flex items-center justify-center gap-2 shadow-md shadow-emerald-600/20' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-lg'></i>
        <span>Chat WhatsApp Admin</span>
      </a>
    </div>
  </div>
</header>

<!-- HERO SECTION -->
<section class='pt-28 sm:pt-36 pb-16 sm:pb-24 relative overflow-hidden bg-gradient-to-b from-sky-50/70 via-white to-slate-50'>
  <div class='absolute top-10 left-1/2 -translate-x-1/2 w-[700px] h-[380px] bg-sky-200/40 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  <div class='absolute top-40 right-10 w-[350px] h-[350px] bg-cyan-100/50 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  
  <div class='max-w-6xl mx-auto px-4 sm:px-6 lg:px-8 text-center'>
    <!-- Badge Status -->
    <div class='inline-flex items-center gap-2 px-4 py-1.5 rounded-full bg-sky-100/90 border border-sky-200 text-sky-900 text-xs sm:text-sm font-semibold mb-6 shadow-sm'>
      <span class='w-2 h-2 rounded-full bg-emerald-500 animate-pulse'></span>
      <span>Aplikasi Presensi Cerdas Sekolah Berbasis AI &amp; Server Lokal Mandiri</span>
    </div>

    <!-- Main Headline -->
    <h1 class='font-heading text-3xl sm:text-5xl lg:text-6xl font-black text-slate-900 tracking-tight leading-[1.15] mb-6'>
      SISKEDIK — Sistem Kehadiran <br class='hidden sm:block'/>
      <span class='text-transparent bg-clip-text bg-gradient-to-r from-sky-600 via-cyan-600 to-teal-500'>
        Peserta Didik by WanDrone APP
      </span>
    </h1>

    <!-- Subtitle -->
    <p class='text-slate-600 text-base sm:text-lg lg:text-xl leading-relaxed mb-8 max-w-3xl mx-auto'>
      Presensi wajah AI offline berkecepatan tinggi, notifikasi WhatsApp real-time langsung ke orang tua, rekapitulasi matriks 1-31 hari otomatis ber-Kop resmi Kemdikbud/Kemenag, dan portal multi-perangkat via WiFi lokal tanpa biaya langganan bulanan.
    </p>

    <!-- Quick Highlights Badges -->
    <div class='grid grid-cols-2 sm:grid-cols-4 gap-3 mb-10 max-w-4xl mx-auto text-left'>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-9 h-9 rounded-xl bg-sky-100 text-sky-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-camera-retro'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Face Recognition AI</span>
          <span class='text-[11px] text-slate-500'>Offline &amp; Voice Audio</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-9 h-9 rounded-xl bg-emerald-100 text-emerald-600 flex items-center justify-center shrink-0'>
          <i class='fa-brands fa-whatsapp text-lg'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>WA Gateway Otomatis</span>
          <span class='text-[11px] text-slate-500'>Antrean Anti-Banned</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-9 h-9 rounded-xl bg-cyan-100 text-cyan-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-wifi'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Portal WiFi Lokal</span>
          <span class='text-[11px] text-slate-500'>Zero-Install HP Siswa/Guru</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-9 h-9 rounded-xl bg-indigo-100 text-indigo-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-file-invoice'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Kop Resmi Otomatis</span>
          <span class='text-[11px] text-slate-500'>Standar Kemdikbud / Kemenag</span>
        </div>
      </div>
    </div>

    <!-- CTA Buttons -->
    <div class='flex flex-col sm:flex-row items-center justify-center gap-4 mb-12'>
      <a class='w-full sm:w-auto px-8 py-4 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-base shadow-lg shadow-emerald-600/30 hover:shadow-xl transition-all flex items-center justify-center gap-3 active:scale-95' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-xl'></i>
        <span>Pesan Aplikasi (WhatsApp {WHATSAPP_DISPLAY})</span>
      </a>
      <a class='w-full sm:w-auto px-8 py-4 rounded-2xl bg-white hover:bg-slate-50 text-slate-800 font-bold text-base border-2 border-slate-200 shadow-sm hover:border-sky-300 hover:shadow-md transition-all flex items-center justify-center gap-3 active:scale-95' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-xl'></i>
        <span>Download Installer (Google Drive)</span>
      </a>
    </div>

    <!-- Hero Image Preview (Real Dashboard Screenshot) -->
    <div class='relative max-w-5xl mx-auto rounded-3xl p-2 sm:p-3 bg-gradient-to-b from-sky-200/60 to-slate-200/40 shadow-2xl border border-white/60'>
      <div class='rounded-2xl overflow-hidden bg-slate-900 border border-slate-200/80 shadow-inner group'>
        <img alt='Tampilan Dashboard SISKEDIK' class='w-full h-auto object-cover group-hover:scale-[1.01] transition-transform duration-500' src='{img_src("dashboard", "02_dashboard_statistik.webp")}'/>
      </div>
      <div class='absolute -bottom-5 left-1/2 -translate-x-1/2 bg-white/95 backdrop-blur-md px-5 py-2 rounded-full border border-slate-200 text-xs font-mono text-slate-600 shadow-lg flex items-center gap-2'>
        <span class='w-2 h-2 rounded-full bg-emerald-500'></span>
        <span>Tangkapan Layar Nyata: Dashboard Administrator SISKEDIK v2026</span>
      </div>
    </div>
  </div>
</section>

<!-- LIVE SCREENSHOT SHOWCASE -->
<section class='py-16 sm:py-24 bg-white border-y border-slate-200' id='showcase'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-3xl mx-auto mb-14'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-sky-100 text-sky-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-display'></i>
        <span>Galeri Tangkapan Layar Nyata (Real Screenshot)</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Antarmuka Modern, Bersih &amp; Sangat Intuitif
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Berikut adalah tampilan visual asli dari aplikasi SISKEDIK yang berjalan langsung di komputer sekolah dan smartphone guru maupun siswa.
      </p>
    </div>

    <!-- Gallery Grid -->
    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6 sm:gap-8'>
      
      <!-- Card 1: Presensi Wajah AI -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Scan Presensi Wajah AI' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("presensi_wajah", "03_presensi_wajah_ai.webp")}'/>
          <span class='absolute top-3 left-3 bg-sky-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            AI Face Recognition
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>1. Scan Presensi Wajah Real-Time</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Peserta didik cukup berdiri di depan kamera. Sistem langsung mencocokkan vektor wajah offline, menyuarakan salam sapaan nama siswa, dan menampilkan kartu notifikasi hijau seketika.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-sky-700 font-semibold'>
            <span><i class='fa-solid fa-volume-high mr-1.5'></i> Audio Sapaan .NET</span>
            <span><i class='fa-solid fa-video mr-1.5'></i> Multi-Kamera USB</span>
          </div>
        </div>
      </div>

      <!-- Card 2: Rekapitulasi Matriks -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Rekapitulasi Kehadiran 3-in-1' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("rekapitulasi", "04_rekapitulasi_terpadu.webp")}'/>
          <span class='absolute top-3 left-3 bg-emerald-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            Rekap Tab &amp; Matriks
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>2. Rekapitulasi 3 Tab &amp; Cetak Kop Resmi</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Satu halaman memuat Rekap Harian, Rekap Bulanan (Matriks 1-31 hari dengan simbol centang ✔ dan persentase kehadiran), serta Rekap Semester siap cetak standar Kemdikbud/Kemenag.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-emerald-700 font-semibold'>
            <span><i class='fa-solid fa-table-cells mr-1.5'></i> Matriks 31 Hari</span>
            <span><i class='fa-solid fa-print mr-1.5'></i> Kop Surat Kemdikbud</span>
          </div>
        </div>
      </div>

      <!-- Card 3: Portal Jaringan & Poster Dual QR -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Portal Jaringan & Poster A4' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("portal_jaringan", "05_portal_jaringan_wifi.webp")}'/>
          <span class='absolute top-3 left-3 bg-cyan-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            WiFi &amp; Dual QR Code
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>3. Portal Jaringan &amp; Poster Siap Tempel A4</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Manajemen koneksi WiFi/Hotspot lokal lengkap dengan fitur <b>Cetak Lembar Panduan Masuk Portal A4</b> berisi Dual QR Code (QR Auto-Connect WiFi + QR Link Portal) siap tempel di mading.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-cyan-700 font-semibold'>
            <span><i class='fa-solid fa-qrcode mr-1.5'></i> Dual QR Code</span>
            <span><i class='fa-solid fa-tower-broadcast mr-1.5'></i> Hotspot Built-in</span>
          </div>
        </div>
      </div>

      <!-- Card 4: WhatsApp Gateway -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='WhatsApp Gateway' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("whatsapp", "06_whatsapp_gateway.webp")}'/>
          <span class='absolute top-3 left-3 bg-emerald-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            WhatsApp Gateway
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>4. WhatsApp Gateway &amp; Notifikasi Ortu</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Terintegrasi langsung tanpa langganan API berbayar. Dilengkapi antrean dinamis 3-7 detik anti-banned dan fitur siaran pengumuman massal ke seluruh orang tua siswa.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-emerald-700 font-semibold'>
            <span><i class='fa-solid fa-shield-halved mr-1.5'></i> Anti-Banned Queue</span>
            <span><i class='fa-solid fa-bullhorn mr-1.5'></i> Broadcast Pengumuman</span>
          </div>
        </div>
      </div>

      <!-- Card 5: Master Peserta Didik -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Manajemen Peserta Didik' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("peserta_didik", "07_peserta_didik.webp")}'/>
          <span class='absolute top-3 left-3 bg-amber-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            Excel Import / Export
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>5. Master Siswa &amp; Import Excel</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Kelola data peserta didik dengan mudah. Tersedia unduh template format Excel resmi, import massal ribuan siswa dalam hitungan detik, serta export database ke Excel kapan saja.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-amber-700 font-semibold'>
            <span><i class='fa-solid fa-file-excel mr-1.5'></i> Format Excel</span>
            <span><i class='fa-solid fa-users mr-1.5'></i> Multi-Kelas</span>
          </div>
        </div>
      </div>

      <!-- Card 6: Portal Mobile di HP -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Portal Smartphone Guru &amp; Siswa' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{img_src("portal_mobile", "13_portal_mobile_menu.webp")}'/>
          <span class='absolute top-3 left-3 bg-purple-600 text-white text-[11px] font-bold px-2.5 py-1 rounded-lg shadow-sm'>
            Mobile Responsive
          </span>
        </div>
        <div class='p-5 sm:p-6 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>6. Portal Mobile HP Guru &amp; Siswa</h3>
            <p class='text-xs sm:text-sm text-slate-600 leading-relaxed mb-3'>
              Arsitektur Zero-Install: Guru dan wali kelas dapat mengabsen siswa di kelas langsung lewat HP. Siswa dapat mengecek riwayat kehadiran mandiri via NISN &amp; tanggal lahir.
            </p>
          </div>
          <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-xs text-purple-700 font-semibold'>
            <span><i class='fa-solid fa-mobile-screen-button mr-1.5'></i> Akses dari HP</span>
            <span><i class='fa-solid fa-id-card mr-1.5'></i> Login NISN</span>
          </div>
        </div>
      </div>

    </div>
  </div>
</section>

<!-- FITUR UNGGULAN SECTION -->
<section class='py-16 sm:py-24 bg-slate-50 relative' id='fitur'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-bolt'></i>
        <span>Fitur Lengkap Dirancang Khusus Pendidikan</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Mengapa Sekolah Anda Membutuhkan SISKEDIK?
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Dibangun berdasarkan kebutuhan riil sekolah di Indonesia untuk mengatasi kendala absensi manual yang lambat, boros kertas, dan minim transparansi kepada orang tua siswa.
      </p>
    </div>

    <!-- Feature Grid 8 Pillars -->
    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6'>
      
      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-sky-100 text-sky-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-server'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Server Mandiri Lokal</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Data sekolah sepenuhnya milik Anda. Berjalan di laptop sekolah tanpa perlu membayar sewa server cloud bulanan atau kuota internet tinggi.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-cyan-100 text-cyan-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-wifi'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Portable Hotspot Built-in</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Sekolah Anda tidak memiliki router WiFi? Cukup satu klik tombol di aplikasi, laptop otomatis memancarkan Hotspot mandiri (SSID: SISKEDIK HOTSPOT).
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-emerald-100 text-emerald-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-brands fa-whatsapp text-2xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Notifikasi WA Otomatis</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Saat anak scan wajah datang atau pulang, pesan WhatsApp otomatis terkirim ke HP wali murid. Meningkatkan rasa aman dan kepercayaan orang tua.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-file-pdf text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Kop Surat Resmi Otomatis</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Laporan rekapitulasi harian, bulanan, dan semester siap cetak PDF dengan Kop Surat resmi berstandar Kemdikbud/Kemenag dan kolom tanda tangan Kepsek.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-amber-100 text-amber-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-file-excel text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Import &amp; Export Excel</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Tidak perlu mengetik satu per satu. Cukup download template format Excel bawaan, isi data siswa/guru, lalu upload untuk proses sinkronisasi instan.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-rose-100 text-rose-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-shield-virus text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Brankas Data Terisolasi</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Folder database SQLite, foto wajah, dan logo tersimpan di direktori khusus yang 100% aman dan tidak akan terhapus saat pembaruan aplikasi.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-teal-100 text-teal-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-cloud-arrow-up text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Backup ZIP &amp; Google Drive</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Fitur pencadangan data mandiri satu paket ZIP sekali klik dan opsi sinkronisasi arsip otomatis ke penyimpanan awan Google Drive sekolah.
        </p>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200/80'>
        <div class='w-12 h-12 rounded-2xl bg-orange-100 text-orange-600 flex items-center justify-center text-xl mb-4'>
          <i class='fa-solid fa-window-restore text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>Autostart &amp; System Tray</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Dapat diatur untuk otomatis menyala saat komputer/laptop sekolah dihidupkan, serta berjalan hening di System Tray Windows tanpa mengganggu aktivitas lain.
        </p>
      </div>

    </div>
  </div>
</section>

<!-- CARA KERJA & ALUR PENGGUNAAN -->
<section class='py-16 sm:py-24 bg-white border-b border-slate-200' id='cara-kerja'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-cyan-100 text-cyan-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-diagram-project'></i>
        <span>Alur Pengoperasian Sangat Mudah</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Hanya 4 Langkah Mudah Mulai Menggunakan
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Tidak memerlukan teknisi khusus. Guru dan staf tata usaha dapat langsung mengoperasikan SISKEDIK dalam beberapa menit.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-4 gap-8 relative'>
      <!-- Step 1 -->
      <div class='flex flex-col items-center text-center'>
        <div class='w-16 h-16 rounded-2xl bg-sky-600 text-white flex items-center justify-center text-2xl font-bold shadow-lg shadow-sky-600/30 mb-5 relative'>
          <span>1</span>
        </div>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>Pasang &amp; Input Data</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Download installer, jalankan di laptop sekolah. Masukkan identitas sekolah dan import data siswa serta guru via template Excel.
        </p>
      </div>

      <!-- Step 2 -->
      <div class='flex flex-col items-center text-center'>
        <div class='w-16 h-16 rounded-2xl bg-cyan-600 text-white flex items-center justify-center text-2xl font-bold shadow-lg shadow-cyan-600/30 mb-5 relative'>
          <span>2</span>
        </div>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>Daftarkan Wajah Siswa</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Buka menu Registrasi Wajah, arahkan siswa ke webcam. Sistem otomatis menyimpan 128-d embedding wajah secara lokal dan aman.
        </p>
      </div>

      <!-- Step 3 -->
      <div class='flex flex-col items-center text-center'>
        <div class='w-16 h-16 rounded-2xl bg-emerald-600 text-white flex items-center justify-center text-2xl font-bold shadow-lg shadow-emerald-600/30 mb-5 relative'>
          <span>3</span>
        </div>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>Scan Presensi Harian</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Di gerbang atau ruang kelas, siswa berdiri di depan kamera. Presensi tercatat seketika, suara salam berbunyi, dan WA terkirim ke ortu.
        </p>
      </div>

      <!-- Step 4 -->
      <div class='flex flex-col items-center text-center'>
        <div class='w-16 h-16 rounded-2xl bg-indigo-600 text-white flex items-center justify-center text-2xl font-bold shadow-lg shadow-indigo-600/30 mb-5 relative'>
          <span>4</span>
        </div>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-2'>Cetak Laporan Otomatis</h3>
        <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
          Kepala Sekolah dan Wali Kelas dapat mencetak rekapitulasi harian, bulanan matriks, atau semesteran ber-Kop resmi siap tanda tangan.
        </p>
      </div>
    </div>
  </div>
</section>

<!-- DUKUNGAN JENJANG SEKOLAH -->
<section class='py-16 sm:py-24 bg-slate-50' id='jenjang'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-3xl mx-auto mb-14'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-purple-100 text-purple-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-school'></i>
        <span>Fleksibel &amp; Menyesuaikan Struktur Pendidikan</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Mendukung Seluruh Jenjang Pendidikan Indonesia
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Format tingkat kelas, penamaan rombel, dan kop surat otomatis menyesuaikan dengan jenjang sekolah yang Anda pilih.
      </p>
    </div>

    <div class='grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6'>
      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200'>
        <span class='text-xs font-mono font-bold text-sky-600 uppercase tracking-wider block mb-2'>Jenjang PAUD / TAUD</span>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-3'>PAUD, TAUD &amp; RA</h3>
        <ul class='space-y-2 text-xs sm:text-sm text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Format Rombel: Kelompok A &amp; B</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Presensi ramah anak dengan audio</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Notifikasi langsung ke bunda/ayah</li>
        </ul>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200'>
        <span class='text-xs font-mono font-bold text-cyan-600 uppercase tracking-wider block mb-2'>Jenjang Dasar</span>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-3'>SD &amp; Madrasah Ibtidaiyah</h3>
        <ul class='space-y-2 text-xs sm:text-sm text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Format Kelas: Kelas 1 s.d 6</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Cetak Matriks Bulanan untuk Rapor</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Portal Wali Kelas per Rombel</li>
        </ul>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200'>
        <span class='text-xs font-mono font-bold text-indigo-600 uppercase tracking-wider block mb-2'>Jenjang Menengah Pertama</span>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-3'>SMP &amp; MTs</h3>
        <ul class='space-y-2 text-xs sm:text-sm text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Format Kelas: 7, 8, 9 (atau 1, 2, 3)</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Pantau keterlambatan jam masuk</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Portal Siswa login via NISN</li>
        </ul>
      </div>

      <div class='light-card p-6 rounded-2xl bg-white border border-slate-200'>
        <span class='text-xs font-mono font-bold text-purple-600 uppercase tracking-wider block mb-2'>Jenjang Menengah Atas &amp; Kejuruan</span>
        <h3 class='font-heading font-bold text-lg text-slate-900 mb-3'>SMA, SMK &amp; MA</h3>
        <ul class='space-y-2 text-xs sm:text-sm text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Format Kelas: 10, 11, 12 (atau 1, 2, 3)</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Scan gerbang multi-titik bersamaan</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-circle-check text-emerald-500'></i> Rekap Semester Komprehensif</li>
        </ul>
      </div>
    </div>
  </div>
</section>

<!-- DOWNLOAD & INSTALLATION SECTION -->
<section class='py-16 sm:py-24 bg-gradient-to-b from-white via-sky-50/50 to-white' id='download'>
  <div class='max-w-5xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='light-card rounded-3xl p-8 sm:p-12 bg-white border-2 border-sky-100 shadow-xl relative overflow-hidden'>
      <div class='absolute -top-12 -right-12 w-48 h-48 bg-sky-100 rounded-full blur-2xl -z-10 pointer-events-none'></div>

      <div class='text-center max-w-2xl mx-auto mb-10'>
        <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-4'>
          <i class='fa-brands fa-google-drive'></i>
          <span>Tautan Unduh Resmi WanDrone APP</span>
        </div>
        <h2 class='font-heading text-2xl sm:text-4xl font-black text-slate-900 tracking-tight mb-4'>
          Unduh Aplikasi SISKEDIK Sekarang
        </h2>
        <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
          Dapatkan paket installer lengkap SISKEDIK langsung dari Google Drive resmi kami. Tanpa iklan, bebas virus, dan siap diinstal di laptop/komputer Windows Anda.
        </p>
      </div>

      <!-- Download Box Detail -->
      <div class='bg-slate-50 border border-slate-200 rounded-2xl p-6 sm:p-8 mb-8'>
        <div class='flex flex-col sm:flex-row items-center justify-between gap-6'>
          <div class='flex items-center gap-4'>
            <div class='w-14 h-14 rounded-2xl bg-amber-100 text-amber-600 flex items-center justify-center text-3xl shrink-0'>
              <i class='fa-brands fa-google-drive'></i>
            </div>
            <div>
              <h4 class='font-heading font-bold text-base sm:text-lg text-slate-900'>Paket Installer SISKEDIK Full Version</h4>
              <p class='text-xs text-slate-500 font-mono mt-0.5'>Format: Installer Windows .exe / ZIP • Arsitektur x64</p>
              <div class='flex flex-wrap items-center gap-3 mt-2 text-xs text-slate-600'>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Bebas Biaya Bulanan</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Offline Server Ready</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Panduan PDF Termasuk</span>
              </div>
            </div>
          </div>
          <a class='w-full sm:w-auto px-8 py-4 rounded-2xl bg-gradient-to-r from-sky-600 to-cyan-600 hover:from-sky-700 hover:to-cyan-700 text-white font-bold text-sm sm:text-base shadow-lg shadow-sky-600/25 hover:shadow-xl transition-all flex items-center justify-center gap-2 active:scale-95 shrink-0' href='{DOWNLOAD_URL}' target='_blank'>
            <i class='fa-solid fa-download text-lg'></i>
            <span>Buka Google Drive</span>
          </a>
        </div>
      </div>

      <!-- System Requirements -->
      <div class='grid grid-cols-1 sm:grid-cols-3 gap-4 text-xs text-slate-600 pt-4 border-t border-slate-200'>
        <div class='flex items-center gap-2'>
          <i class='fa-brands fa-windows text-sky-600 text-base'></i>
          <span><b>OS:</b> Windows 10 / 11 (64-bit)</span>
        </div>
        <div class='flex items-center gap-2'>
          <i class='fa-solid fa-microchip text-sky-600 text-base'></i>
          <span><b>Hardware:</b> Min. Celeron / Core i3, RAM 4GB</span>
        </div>
        <div class='flex items-center gap-2'>
          <i class='fa-solid fa-camera text-sky-600 text-base'></i>
          <span><b>Kamera:</b> Webcam Laptop / Webcam USB 720p</span>
        </div>
      </div>
    </div>
  </div>
</section>

<!-- KONSULTASI & PEMESANAN WHATSAPP SECTION -->
<section class='py-16 sm:py-24 bg-white border-t border-slate-200' id='konsultasi'>
  <div class='max-w-4xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-12'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-brands fa-whatsapp'></i>
        <span>Pemesanan &amp; Konsultasi Resmi</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Hubungi Kami &amp; Dapatkan Penawaran Khusus
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Ingin konsultasi kebutuhan presensi sekolah Anda, request fitur tambahan, atau panduan instalasi? Tim WanDrone APP siap membantu Anda.
      </p>
    </div>

    <!-- Interactive WhatsApp Order Form -->
    <div class='light-card rounded-3xl p-6 sm:p-10 bg-slate-50 border border-slate-200 shadow-lg' id='form-konsultasi-section'>
      <form class='space-y-5' id='order-form'>
        <div class='grid grid-cols-1 sm:grid-cols-2 gap-5'>
          <div>
            <label class='block text-xs font-bold text-slate-700 uppercase tracking-wider mb-2' for='order-name'>
              Nama Kontak / Guru / Admin *
            </label>
            <input class='w-full px-4 py-3 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-name' placeholder='Contoh: Bapak Hidayat' required='required' type='text'/>
          </div>
          <div>
            <label class='block text-xs font-bold text-slate-700 uppercase tracking-wider mb-2' for='order-school'>
              Nama Sekolah / Madrasah *
            </label>
            <input class='w-full px-4 py-3 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-school' placeholder='Contoh: SMP Negeri 1 Palembang' required='required' type='text'/>
          </div>
        </div>

        <div class='grid grid-cols-1 sm:grid-cols-2 gap-5'>
          <div>
            <label class='block text-xs font-bold text-slate-700 uppercase tracking-wider mb-2' for='order-level'>
              Jenjang Sekolah *
            </label>
            <select class='w-full px-4 py-3 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-level'>
              <option value='PAUD/TAUD'>PAUD / TAUD / RA</option>
              <option value='SD/MI'>SD / Madrasah Ibtidaiyah (MI)</option>
              <option selected='selected' value='SMP/MTs'>SMP / MTs</option>
              <option value='SMA/SMK/MA'>SMA / SMK / MA</option>
              <option value='Pondok Pesantren'>Pondok Pesantren / Yayasan Terpadu</option>
            </select>
          </div>
          <div>
            <label class='block text-xs font-bold text-slate-700 uppercase tracking-wider mb-2' for='order-students'>
              Estimasi Jumlah Peserta Didik
            </label>
            <select class='w-full px-4 py-3 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-students'>
              <option value='1 - 100 Siswa'>1 - 100 Siswa</option>
              <option selected='selected' value='100 - 300 Siswa'>100 - 300 Siswa</option>
              <option value='300 - 600 Siswa'>300 - 600 Siswa</option>
              <option value='Lebih dari 600 Siswa'>Lebih dari 600 Siswa</option>
            </select>
          </div>
        </div>

        <div>
          <label class='block text-xs font-bold text-slate-700 uppercase tracking-wider mb-2' for='order-notes'>
            Pertanyaan / Kebutuhan Khusus (Opsional)
          </label>
          <textarea class='w-full px-4 py-3 rounded-xl border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white resize-y' id='order-notes' placeholder='Tuliskan pertanyaan Anda seputar aktivasi lisensi, request penyesuaian kop surat, atau panduan setup WiFi...' rows='3'></textarea>
        </div>

        <button class='w-full py-4 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm sm:text-base shadow-lg shadow-emerald-600/30 hover:shadow-xl transition-all flex items-center justify-center gap-2 active:scale-95' type='submit'>
          <i class='fa-brands fa-whatsapp text-xl'></i>
          <span>Kirim Formulir ke WhatsApp Pemesanan ({WHATSAPP_DISPLAY})</span>
        </button>
      </form>
    </div>
  </div>
</section>

<!-- FAQ SECTION -->
<section class='py-16 sm:py-24 bg-slate-50 border-t border-slate-200' id='faq'>
  <div class='max-w-4xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-14'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-slate-200 text-slate-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-circle-question'></i>
        <span>Frequently Asked Questions</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Pertanyaan yang Sering Diajukan
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Semua jawaban penting seputar penggunaan, instalasi, dan lisensi aplikasi SISKEDIK.
      </p>
    </div>

    <!-- Accordion Items -->
    <div class='space-y-4'>
      
      <div class='light-card rounded-2xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-6 py-4 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm sm:text-base focus:outline-none'>
          <span>Apakah presensi pengenalan wajah membutuhkan koneksi internet?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-6 pb-5 text-xs sm:text-sm text-slate-600 leading-relaxed border-t border-slate-100 pt-3'>
          <b>TIDAK</b>. Pengenalan wajah AI di SISKEDIK beroperasi 100% secara offline menggunakan deep learning facial embedding yang dieksekusi langsung oleh CPU/GPU laptop Anda. Tidak ada data wajah yang dikirim ke internet, sehingga sangat aman dan hemat biaya.
        </div>
      </div>

      <div class='light-card rounded-2xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-6 py-4 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm sm:text-base focus:outline-none'>
          <span>Bagaimana cara guru dan siswa mengakses aplikasi dari smartphone?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-6 pb-5 text-xs sm:text-sm text-slate-600 leading-relaxed border-t border-slate-100 pt-3'>
          Guru dan siswa cukup menghubungkan smartphone ke WiFi yang sama dengan laptop server (atau tersambung ke Hotspot bawaan SISKEDIK). Siswa cukup memindai <b>QR Code Portal</b> yang sudah dicetak di mading atau membuka URL yang tertera di browser HP tanpa perlu instalasi aplikasi di Play Store / App Store (<i>Zero-Install Architecture</i>).
        </div>
      </div>

      <div class='light-card rounded-2xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-6 py-4 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm sm:text-base focus:outline-none'>
          <span>Bagaimana jika sekolah kami belum memiliki router WiFi?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-6 pb-5 text-xs sm:text-sm text-slate-600 leading-relaxed border-t border-slate-100 pt-3'>
          SISKEDIK sudah dilengkapi fitur <b>Kontrol Hotspot Portable Mandiri</b>. Cukup klik tombol <i>"Aktifkan Hotspot"</i> di menu Portal Jaringan, laptop Anda akan memancarkan WiFi mandiri dengan SSID <code>SISKEDIK HOTSPOT</code> (sandi: <code>12345678</code>) yang dapat langsung disambungkan oleh HP guru dan siswa.
        </div>
      </div>

      <div class='light-card rounded-2xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-6 py-4 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm sm:text-base focus:outline-none'>
          <span>Apakah nomor WhatsApp sekolah rawan terblokir saat mengirim notifikasi?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-6 pb-5 text-xs sm:text-sm text-slate-600 leading-relaxed border-t border-slate-100 pt-3'>
          SISKEDIK dirancang dengan <b>Antrean Pesan Cerdas (Anti-Banned Queue)</b> yang memberikan jeda acak 3 hingga 7 detik per pengiriman pesan WhatsApp. Hal ini meniru perilaku manusia alami sehingga nomor WhatsApp sekolah aman dari pemblokiran massal.
        </div>
      </div>

      <div class='light-card rounded-2xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-6 py-4 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm sm:text-base focus:outline-none'>
          <span>Apakah data absensi dan foto wajah aman saat aplikasi diperbarui (update)?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-6 pb-5 text-xs sm:text-sm text-slate-600 leading-relaxed border-t border-slate-100 pt-3'>
          <b>SANGAT AMAN</b>. Seluruh basis data SQLite, vektor wajah, foto profil siswa, dan logo sekolah tersimpan di folder terisolasi <code>data/</code>. Saat Anda menginstal pembaruan aplikasi baru atau menimpa file program, folder <code>data/</code> ini tidak akan pernah terhapus atau tertimpa.
        </div>
      </div>

    </div>
  </div>
</section>

<!-- FOOTER -->
<footer class='bg-slate-900 text-white pt-16 pb-12 border-t border-slate-800'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='grid grid-cols-1 md:grid-cols-4 gap-10 mb-12'>
      
      <div class='md:col-span-2'>
        <div class='flex items-center gap-3 mb-4'>
          <div class='w-10 h-10 rounded-xl bg-gradient-to-tr from-sky-500 to-cyan-400 flex items-center justify-center text-white shadow-md'>
            <i class='fa-solid fa-graduation-cap text-xl'></i>
          </div>
          <div>
            <span class='font-heading text-xl font-black text-white block'>SISKEDIK</span>
            <span class='text-xs font-mono text-slate-400'>Sistem Kehadiran Peserta Didik by WanDrone APP</span>
          </div>
        </div>
        <p class='text-xs sm:text-sm text-slate-400 max-w-md leading-relaxed mb-4'>
          Solusi terpadu presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi WhatsApp real-time ke orang tua, dan rekapitulasi otomatis ber-Kop resmi Kemdikbud/Kemenag.
        </p>
        <p class='text-xs text-slate-500 font-mono'>
          📍 Dikelola &amp; Dikembangkan oleh <b>WanDrone APP</b> (Palembang, Indonesia)
        </p>
      </div>

      <div>
        <h4 class='font-heading font-bold text-sm text-white mb-4 uppercase tracking-wider'>Tautan Cepat</h4>
        <ul class='space-y-2.5 text-xs sm:text-sm text-slate-400'>
          <li><a class='hover:text-sky-400 transition-colors' href='#fitur'>Fitur Unggulan</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#showcase'>Tampilan Aplikasi</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#cara-kerja'>Alur Pengoperasian</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#jenjang'>Jenjang Pendidikan</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='{DOWNLOAD_URL}' target='_blank'>Unduh via Google Drive</a></li>
        </ul>
      </div>

      <div>
        <h4 class='font-heading font-bold text-sm text-white mb-4 uppercase tracking-wider'>Pemesanan &amp; Lisensi</h4>
        <p class='text-xs text-slate-400 mb-3'>
          Konsultasi aktivasi lisensi resmi, panduan remote setup, dan penyesuaian kebutuhan sekolah Anda:
        </p>
        <a class='inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs shadow-sm transition-all' href='{wa_order_url}' target='_blank'>
          <i class='fa-brands fa-whatsapp text-base'></i>
          <span>WhatsApp: {WHATSAPP_DISPLAY}</span>
        </a>
      </div>

    </div>

    <div class='border-t border-slate-800 pt-8 flex flex-col sm:flex-row items-center justify-between text-xs text-slate-500 gap-4'>
      <div>
        &#169; 2026 <b>SISKEDIK by WanDrone APP</b>. Seluruh Hak Cipta Dilindungi Undang-Undang.
      </div>
      <div class='flex items-center gap-4'>
        <a class='hover:text-slate-400' href='{REF_BLOG_URL}' target='_blank'>WanDrone Official</a>
        <span>•</span>
        <a class='hover:text-slate-400' href='{BLOG_URL}' target='_blank'>SISKEDIK Blogspot</a>
      </div>
    </div>
  </div>
</footer>

<!-- MOBILE STICKY BOTTOM BAR -->
<div class='lg:hidden fixed bottom-0 left-0 right-0 z-50 bg-white/95 backdrop-blur-md border-t border-slate-200 px-4 py-2.5 shadow-2xl flex items-center justify-between gap-3'>
  <div class='flex items-center gap-2.5'>
    <div class='w-9 h-9 rounded-xl bg-sky-600 text-white flex items-center justify-center text-base shrink-0'>
      <i class='fa-solid fa-graduation-cap'></i>
    </div>
    <div>
      <span class='font-heading font-bold text-xs text-slate-900 block leading-tight'>SISKEDIK APP</span>
      <span class='text-[10px] text-emerald-600 font-semibold flex items-center gap-1'>
        <span class='w-1.5 h-1.5 rounded-full bg-emerald-500 animate-pulse'></span> Respon Cepat WA
      </span>
    </div>
  </div>
  <div class='flex items-center gap-2'>
    <a class='min-h-[40px] px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 font-bold text-xs flex items-center gap-1.5 border border-slate-300' href='{DOWNLOAD_URL}' target='_blank'>
      <i class='fa-brands fa-google-drive text-amber-500'></i>
      <span>Unduh</span>
    </a>
    <a class='min-h-[40px] px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-xs flex items-center gap-1.5 shadow-md shadow-emerald-600/30' href='{wa_order_url}' target='_blank'>
      <i class='fa-brands fa-whatsapp text-base'></i>
      <span>Order WA</span>
    </a>
  </div>
</div>

<!-- FLOATING WHATSAPP BUTTON (DESKTOP &amp; TABLET) -->
<aside aria-label='WhatsApp Floating Button' class='hidden lg:block fixed bottom-6 right-6 z-40'>
  <a class='w-14 h-14 rounded-full bg-emerald-600 hover:bg-emerald-700 text-white flex items-center justify-center text-2xl shadow-xl shadow-emerald-600/40 hover:scale-110 active:scale-95 transition-all relative group' href='{wa_order_url}' target='_blank'>
    <i class='fa-brands fa-whatsapp'></i>
    <span class='absolute -top-1 -right-1 w-3.5 h-3.5 bg-red-500 rounded-full border-2 border-white'></span>
  </a>
</aside>
"""

# ==============================================================================
# 2. GENERATE REVIEW_HALAMAN.HTML
# ==============================================================================
print("[*] Generating review_halaman.html...")
review_html_content = f"""<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=5.0">
  <title>SISKEDIK — Sistem Kehadiran Peserta Didik by WanDrone APP</title>
  <meta name="description" content="Aplikasi presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi WhatsApp real-time ke orang tua, rekapitulasi matriks 1-31 hari otomatis ber-Kop resmi Kemdikbud/Kemenag, dan portal multi-perangkat via WiFi lokal.">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800;900&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;700&display=swap" rel="stylesheet">
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    tailwind.config = {{
      theme: {{
        extend: {{
          fontFamily: {{
            heading: ['Outfit', 'sans-serif'],
            sans: ['Plus Jakarta Sans', 'sans-serif'],
            mono: ['JetBrains Mono', 'monospace'],
          }},
          colors: {{
            brand: {{
              sky: '#0284c7',
              skyDark: '#0369a1',
              skyLight: '#e0f2fe',
              cyan: '#0891b2',
              wa: '#16a34a',
              waDark: '#15803d',
            }}
          }}
        }}
      }}
    }}
  </script>
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">
  <style>
    :root {{
      --primary: #0284c7;
      --primary-dark: #0369a1;
      --primary-light: #e0f2fe;
      --whatsapp: #16a34a;
      --bg-main: #f8fafc;
      --bg-card: #ffffff;
      --text-heading: #0f172a;
      --text-body: #334155;
      --border-light: #e2e8f0;
      --border-hover: #bae6fd;
    }}
    * {{
      scroll-behavior: smooth;
      -webkit-tap-highlight-color: transparent;
    }}
    section[id] {{
      scroll-margin-top: 5rem;
    }}
    body {{
      font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background-color: var(--bg-main);
      color: var(--text-body);
      overflow-x: hidden;
    }}
    h1, h2, h3, h4, .font-heading {{
      font-family: 'Outfit', sans-serif;
      color: var(--text-heading);
    }}
    .light-card {{
      background: #ffffff;
      border: 1px solid var(--border-light);
      box-shadow: 0 4px 20px -2px rgba(15, 23, 42, 0.05), 0 2px 6px -1px rgba(15, 23, 42, 0.03);
      transition: all 0.3s cubic-bezier(0.16, 1, 0.3, 1);
    }}
    .light-card:hover {{
      transform: translateY(-4px);
      box-shadow: 0 16px 32px -4px rgba(2, 132, 199, 0.12), 0 4px 12px -2px rgba(15, 23, 42, 0.06);
      border-color: var(--border-hover);
    }}
    .glass-nav-light {{
      background: rgba(255, 255, 255, 0.95);
      backdrop-filter: blur(16px);
      -webkit-backdrop-filter: blur(16px);
      border-bottom: 1px solid rgba(226, 232, 240, 0.85);
    }}
    ::-webkit-scrollbar {{
      width: 7px;
    }}
    ::-webkit-scrollbar-track {{
      background: #f1f5f9;
    }}
    ::-webkit-scrollbar-thumb {{
      background: #cbd5e1;
      border-radius: 9999px;
    }}
    ::-webkit-scrollbar-thumb:hover {{
      background: #94a3b8;
    }}
  </style>
</head>
<body class="bg-slate-50 text-slate-700 antialiased selection:bg-sky-100 selection:text-sky-900 pb-20 lg:pb-0">
{get_page_content(is_xml=False)}

<script>
  const CONFIG = {{
    WHATSAPP_NUMBER: '{WHATSAPP_NUMBER}',
    BRAND_NAME: 'SISKEDIK by WanDrone APP'
  }};

  document.addEventListener('DOMContentLoaded', () => {{
    // Mobile Drawer Navbar
    const menuToggle = document.getElementById('menu-toggle');
    const mobileMenu = document.getElementById('mobile-menu');
    const navLinks = document.querySelectorAll('.mobile-nav-link');
    const header = document.getElementById('main-header');

    if (menuToggle && mobileMenu) {{
      menuToggle.addEventListener('click', () => {{
        mobileMenu.classList.toggle('hidden');
      }});

      navLinks.forEach(link => {{
        link.addEventListener('click', () => {{
          mobileMenu.classList.add('hidden');
        }});
      }});
    }}

    window.addEventListener('scroll', () => {{
      if (!header) return;
      if (window.scrollY > 20) {{
        header.classList.add('shadow-md', 'bg-white/98');
      }} else {{
        header.classList.remove('shadow-md', 'bg-white/98');
      }}
    }});

    // WhatsApp Order Form Handler
    const form = document.getElementById('order-form');
    if (form) {{
      form.addEventListener('submit', (e) => {{
        e.preventDefault();
        const name = document.getElementById('order-name').value.trim();
        const school = document.getElementById('order-school').value.trim();
        const level = document.getElementById('order-level').value;
        const students = document.getElementById('order-students').value;
        const notes = document.getElementById('order-notes').value.trim();

        const message = `Halo WanDrone APP!\n` +
          `Saya tertarik untuk memesan / konsultasi Aplikasi SISKEDIK (Sistem Kehadiran Peserta Didik):\n\n` +
          `👤 Nama: ${{name}}\n` +
          `🏫 Nama Sekolah: ${{school}}\n` +
          `📚 Jenjang: ${{level}}\n` +
          `👥 Estimasi Siswa: ${{students}}\n` +
          (notes ? `📝 Catatan/Kebutuhan: ${{notes}}\n` : '') +
          `\nMohon informasi aktivasi lisensi dan panduan implementasinya ya Min. Terima kasih!`;

        const waUrl = `https://api.whatsapp.com/send?phone=${{CONFIG.WHATSAPP_NUMBER}}&text=${{encodeURIComponent(message)}}`;
        window.open(waUrl, '_blank');
      }});
    }}

    // FAQ Accordion
    const faqToggles = document.querySelectorAll('.faq-toggle');
    faqToggles.forEach(toggle => {{
      toggle.addEventListener('click', () => {{
        const content = toggle.nextElementSibling;
        const icon = toggle.querySelector('.faq-icon');
        const isExpanded = !content.classList.contains('hidden');

        document.querySelectorAll('.faq-content').forEach(c => c.classList.add('hidden'));
        document.querySelectorAll('.faq-icon').forEach(i => i.classList.remove('rotate-180'));

        if (!isExpanded) {{
          content.classList.remove('hidden');
          if (icon) icon.classList.add('rotate-180');
        }}
      }});
    }});
  }});
</script>
</body>
</html>
"""

with open(base_dir / "review_halaman.html", "w", encoding="utf-8") as f:
    f.write(review_html_content)

# Also write index.html in the same directory for direct web serving
with open(base_dir / "index.html", "w", encoding="utf-8") as f:
    f.write(review_html_content)

print("[OK] review_halaman.html & index.html generated successfully!")

# ==============================================================================
# 3. GENERATE BLOGGER THEME XML
# ==============================================================================
print("[*] Generating siskedik_blogger_theme.xml...")
blogger_xml_content = f"""<?xml version="1.0" encoding="UTF-8" ?>
<!DOCTYPE html>
<html b:version='2' class='v2' dir='ltr' xmlns='http://www.w3.org/1999/xhtml' xmlns:b='http://www.google.com/2005/gml/b' xmlns:data='http://www.google.com/2005/gml/data' xmlns:expr='http://www.google.com/2005/gml/expr'>
<head>
  <meta charset='UTF-8'/>
  <meta content='width=device-width, initial-scale=1.0, maximum-scale=5.0' name='viewport'/>
  <title><data:blog.pageTitle/></title>
  <meta content='SISKEDIK - Sistem Kehadiran Peserta Didik by WanDrone APP. Aplikasi presensi cerdas sekolah dengan pengenalan wajah AI offline, notifikasi WhatsApp real-time ke orang tua, rekapitulasi matriks 1-31 hari ber-Kop resmi Kemdikbud/Kemenag.' name='description'/>
  <meta content='siskedik, absensi wajah sekolah, aplikasi presensi siswa, wandrone app, absen whatsapp sekolah, rekap absensi kemdikbud' name='keywords'/>

  <!-- Open Graph -->
  <meta content='SISKEDIK — Sistem Kehadiran Peserta Didik by WanDrone APP' property='og:title'/>
  <meta content='Presensi Wajah AI Offline, Notifikasi WhatsApp Ortu, Portal WiFi Lokal, dan Rekapitulasi Kop Resmi Kemdikbud / Kemenag.' property='og:description'/>
  <meta content='website' property='og:type'/>

  <!-- Google Fonts -->
  <link href='https://fonts.googleapis.com' rel='preconnect'/>
  <link crossorigin='anonymous' href='https://fonts.gstatic.com' rel='preconnect'/>
  <link href='https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800;900&amp;family=Plus+Jakarta+Sans:wght@400;500;600;700;800&amp;family=JetBrains+Mono:wght@500;700&amp;display=swap' rel='stylesheet'/>

  <!-- Tailwind CSS CDN -->
  <script src='https://cdn.tailwindcss.com'></script>
  <script type='text/javascript'>
    //<![CDATA[
    tailwind.config = {{
      theme: {{
        extend: {{
          fontFamily: {{
            heading: ['Outfit', 'sans-serif'],
            sans: ['Plus Jakarta Sans', 'sans-serif'],
            mono: ['JetBrains Mono', 'monospace'],
          }},
          colors: {{
            brand: {{
              sky: '#0284c7',
              skyDark: '#0369a1',
              skyLight: '#e0f2fe',
              cyan: '#0891b2',
              wa: '#16a34a',
              waDark: '#15803d',
            }}
          }}
        }}
      }}
    }}
    //]]>
  </script>

  <!-- Font Awesome 6 Icons -->
  <link href='https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css' rel='stylesheet'/>

  <!-- Blogger Skin Requirement -->
  <b:skin><![CDATA[
  /* Reset default Blogger styles */
  body {
    margin: 0;
    padding: 0;
  }
  .main {
    display: none;
  }
  :root {
    --primary: #0284c7;
    --primary-dark: #0369a1;
    --primary-light: #e0f2fe;
    --whatsapp: #16a34a;
    --bg-main: #f8fafc;
    --bg-card: #ffffff;
    --text-heading: #0f172a;
    --text-body: #334155;
    --border-light: #e2e8f0;
    --border-hover: #bae6fd;
  }
  * {
    scroll-behavior: smooth;
    -webkit-tap-highlight-color: transparent;
  }
  section[id] {
    scroll-margin-top: 5rem;
  }
  body {
    font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background-color: var(--bg-main);
    color: var(--text-body);
    overflow-x: hidden;
  }
  h1, h2, h3, h4, .font-heading {
    font-family: 'Outfit', sans-serif;
    color: var(--text-heading);
  }
  .light-card {
    background: #ffffff;
    border: 1px solid var(--border-light);
    box-shadow: 0 4px 20px -2px rgba(15, 23, 42, 0.05), 0 2px 6px -1px rgba(15, 23, 42, 0.03);
    transition: all 0.3s cubic-bezier(0.16, 1, 0.3, 1);
  }
  .light-card:hover {
    transform: translateY(-4px);
    box-shadow: 0 16px 32px -4px rgba(2, 132, 199, 0.12), 0 4px 12px -2px rgba(15, 23, 42, 0.06);
    border-color: var(--border-hover);
  }
  .glass-nav-light {
    background: rgba(255, 255, 255, 0.95);
    backdrop-filter: blur(16px);
    -webkit-backdrop-filter: blur(16px);
    border-bottom: 1px solid rgba(226, 232, 240, 0.85);
  }
  ::-webkit-scrollbar {
    width: 7px;
  }
  ::-webkit-scrollbar-track {
    background: #f1f5f9;
  }
  ::-webkit-scrollbar-thumb {
    background: #cbd5e1;
    border-radius: 9999px;
  }
  ::-webkit-scrollbar-thumb:hover {
    background: #94a3b8;
  }
  ]]></b:skin>
</head>
<body class='bg-slate-50 text-slate-700 antialiased selection:bg-sky-100 selection:text-sky-900 pb-20 lg:pb-0'>

{get_page_content(is_xml=True)}

<!-- Mandatory Blogger Section & Widget -->
<div class='main section' id='main'>
  <b:section class='main' id='main-section' showaddelement='yes'>
    <b:widget id='Blog1' locked='true' title='Blog Posts' type='Blog'>
      <b:includable id='main'>
        <div class='hidden'>
          <b:loop values='data:posts' var='post'>
            <article>
              <h2><data:post.title/></h2>
              <div><data:post.body/></div>
            </article>
          </b:loop>
        </div>
      </b:includable>
    </b:widget>
  </b:section>
</div>

<!-- JavaScript Logic (Strict CDATA for Blogger) -->
<script type='text/javascript'>
  //<![CDATA[
  const CONFIG = {{
    WHATSAPP_NUMBER: '{WHATSAPP_NUMBER}',
    BRAND_NAME: 'SISKEDIK by WanDrone APP'
  }};

  document.addEventListener('DOMContentLoaded', () => {{
    // Mobile Drawer Navbar
    const menuToggle = document.getElementById('menu-toggle');
    const mobileMenu = document.getElementById('mobile-menu');
    const navLinks = document.querySelectorAll('.mobile-nav-link');
    const header = document.getElementById('main-header');

    if (menuToggle && mobileMenu) {{
      menuToggle.addEventListener('click', () => {{
        mobileMenu.classList.toggle('hidden');
      }});

      navLinks.forEach(link => {{
        link.addEventListener('click', () => {{
          mobileMenu.classList.add('hidden');
        }});
      }});
    }}

    window.addEventListener('scroll', () => {{
      if (!header) return;
      if (window.scrollY > 20) {{
        header.classList.add('shadow-md', 'bg-white/98');
      }} else {{
        header.classList.remove('shadow-md', 'bg-white/98');
      }}
    }});

    // WhatsApp Order Form Handler
    const form = document.getElementById('order-form');
    if (form) {{
      form.addEventListener('submit', (e) => {{
        e.preventDefault();
        const name = document.getElementById('order-name').value.trim();
        const school = document.getElementById('order-school').value.trim();
        const level = document.getElementById('order-level').value;
        const students = document.getElementById('order-students').value;
        const notes = document.getElementById('order-notes').value.trim();

        const message = `Halo WanDrone APP!\n` +
          `Saya tertarik untuk memesan / konsultasi Aplikasi SISKEDIK (Sistem Kehadiran Peserta Didik):\n\n` +
          `👤 Nama: ${{name}}\n` +
          `🏫 Nama Sekolah: ${{school}}\n` +
          `📚 Jenjang: ${{level}}\n` +
          `👥 Estimasi Siswa: ${{students}}\n` +
          (notes ? `📝 Catatan/Kebutuhan: ${{notes}}\n` : '') +
          `\nMohon informasi aktivasi lisensi dan panduan implementasinya ya Min. Terima kasih!`;

        const waUrl = `https://api.whatsapp.com/send?phone=${{CONFIG.WHATSAPP_NUMBER}}&text=${{encodeURIComponent(message)}}`;
        window.open(waUrl, '_blank');
      }});
    }}

    // FAQ Accordion
    const faqToggles = document.querySelectorAll('.faq-toggle');
    faqToggles.forEach(toggle => {{
      toggle.addEventListener('click', () => {{
        const content = toggle.nextElementSibling;
        const icon = toggle.querySelector('.faq-icon');
        const isExpanded = !content.classList.contains('hidden');

        document.querySelectorAll('.faq-content').forEach(c => c.classList.add('hidden'));
        document.querySelectorAll('.faq-icon').forEach(i => i.classList.remove('rotate-180'));

        if (!isExpanded) {{
          content.classList.remove('hidden');
          if (icon) icon.classList.add('rotate-180');
        }}
      }});
    }});
  }});
  //]]>
</script>
</body>
</html>
"""

with open(base_dir / "siskedik_blogger_theme.xml", "w", encoding="utf-8") as f:
    f.write(blogger_xml_content)

print("[OK] siskedik_blogger_theme.xml generated successfully!")

# ==============================================================================
# 4. GENERATE BACKUP WORD DOCUMENT (.DOCX)
# ==============================================================================
print("[*] Generating Backup_Informasi_Web_SISKEDIK.docx...")

doc = docx.Document()

# Set standard margins (1 inch)
for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# Helper for styling
def add_title(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(22)
    run.font.bold = True
    run.font.color.rgb = RGBColor(2, 132, 199) # Sky Blue
    return p

def add_subtitle(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(18)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(100, 116, 139) # Slate 500
    return p

def add_heading_1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = RGBColor(15, 23, 42) # Slate 900
    return p

def add_heading_2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = RGBColor(3, 105, 161) # Sky Dark
    return p

def add_paragraph(text, bold_prefix="", italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Arial"
        r_pre.font.size = Pt(10.5)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(15, 23, 42)
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(10.5)
    r.font.italic = italic
    r.font.color.rgb = RGBColor(51, 65, 85)
    return p

def add_bullet(text, bold_prefix=""):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Arial"
        r_pre.font.size = Pt(10.5)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(15, 23, 42)
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(10.5)
    r.font.color.rgb = RGBColor(51, 65, 85)
    return p

def add_callout(text, title="PENTING:"):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Inches(6.5)
    cell = table.cell(0, 0)
    shd = parse_xml(r'<w:shd {} w:fill="F0F9FF"/>'.format(nsdecls('w')))
    cell._tc.get_or_add_tcPr().append(shd)
    borders = parse_xml(r'''
        <w:tcBorders {} >
            <w:top w:val="none"/>
            <w:left w:val="single" w:sz="24" w:space="0" w:color="0284C7"/>
            <w:bottom w:val="none"/>
            <w:right w:val="none"/>
        </w:tcBorders>
    '''.format(nsdecls('w')))
    cell._tc.get_or_add_tcPr().append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    r_t = p.add_run(f"📌 {title} ")
    r_t.font.bold = True
    r_t.font.color.rgb = RGBColor(3, 105, 161)
    r_c = p.add_run(text)
    r_c.font.size = Pt(10)
    r_c.font.color.rgb = RGBColor(30, 41, 59)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

# Document Header & Title
add_title("DOKUMENTASI INFORMASI & MATERI WEB SISKEDIK")
add_subtitle("Sistem Kehadiran Peserta Didik by WanDrone APP\nArsip Resmi Cadangan Informasi Halaman Web (https://siskedik.blogspot.com)")

# Section 1: Profil & Identitas Produk
add_heading_1("1. Identitas & Gambaran Umum Produk")
add_paragraph(" adalah aplikasi presensi cerdas terintegrasi yang dirancang khusus untuk lingkungan pendidikan Indonesia (PAUD/TAUD, SD/MI, SMP/MTs, SMA/SMK/MA).", "SISKEDIK (Sistem Kehadiran Peserta Didik)")
add_paragraph("Aplikasi beroperasi secara Server Lokal Mandiri pada laptop/komputer sekolah, sekaligus memancarkan portal web terpadu ke seluruh perangkat (HP/Laptop Guru, Wali Kelas, dan Siswa) melalui jaringan WiFi lokal tanpa perlu instalasi aplikasi di sisi klien (Zero-Install Architecture).")

# Table Kontak & Tautan
table = doc.add_table(rows=5, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = 'Table Grid'
items = [
    ("Nama Aplikasi", "SISKEDIK — Sistem Kehadiran Peserta Didik"),
    ("Developer / Brand", "WanDrone APP (by Wanda Putra Perkasa)"),
    ("Website Resmi", "https://siskedik.blogspot.com (Referensi: https://wandroneplg.blogspot.com)"),
    ("WhatsApp Pemesanan", "085175009498 / 0851-7500-9498 (https://wa.me/6285175009498)"),
    ("Link Download Aplikasi", "https://drive.google.com/drive/u/2/folders/1RkvbZrZ2OLClUFHLDL6i8LXn4B_-1Sv7")
]
for i, (k, v) in enumerate(items):
    c0 = table.cell(i, 0)
    c1 = table.cell(i, 1)
    c0.width = Inches(2.2)
    c1.width = Inches(4.3)
    c0.paragraphs[0].text = k
    c0.paragraphs[0].runs[0].font.bold = True
    c0.paragraphs[0].runs[0].font.size = Pt(9.5)
    c1.paragraphs[0].text = v
    c1.paragraphs[0].runs[0].font.size = Pt(9.5)

doc.add_paragraph().paragraph_format.space_after = Pt(6)

# Section 2: Rangkuman Seluruh Fitur Utama
add_heading_1("2. Rangkuman Seluruh Fitur Unggulan SISKEDIK")

add_heading_2("2.1. Presensi Pengenalan Wajah AI (Face Recognition Offline)")
add_bullet("Deteksi dan pengenalan wajah berkecepatan tinggi (< 1 detik) menggunakan 128-d deep learning embedding.")
add_bullet("Berjalan 100% offline tanpa membutuhkan akses internet sama sekali untuk proses scan presensi.")
add_bullet("Dukungan pemilihan perangkat kamera yang fleksibel: Webcam internal laptop, Webcam USB eksternal, maupun kamera virtual nirkabel (DroidCam/OBS).")
add_bullet("Fitur Audio Sapaan Suara Alami (.NET Native Speech Synthesizer) yang secara ramah menyebutkan nama siswa: 'Presensi berhasil. Selamat pagi/siang, [Nama Siswa]!'.")
add_bullet("Kartu notifikasi pop-up visual berwarna hijau seketika muncul di layar operator saat kehadiran terverifikasi.")

add_heading_2("2.2. WhatsApp Gateway Terpadu & Notifikasi Orang Tua")
add_bullet("Kirim pesan otomatis ke WhatsApp orang tua/wali murid saat siswa melakukan scan presensi datang maupun pulang.")
add_bullet("Dilengkapi antrean cerdas (Anti-Banned Queue) dengan jeda dinamis 3-7 detik per pesan untuk menjaga nomor WA sekolah tetap aman.")
add_bullet("Template pesan dinamis mendukung variabel: {nama}, {kelas}, {status}, {jam}, {tanggal}, dan {sekolah}.")
add_bullet("Fitur Broadcast / Siaran Pengumuman Massal ke seluruh kontak orang tua siswa atau difilter per kelas tertentu.")

add_heading_2("2.3. Portal Jaringan Terpadu & Zero-Install Architecture")
add_bullet("Guru, staf, dan siswa dapat mengakses portal presensi langsung melalui browser smartphone tanpa install aplikasi APK/App Store.")
add_bullet("Deteksi otomatis status koneksi WiFi komputer laptop dan alamat IP lokal.")
add_bullet("Hotspot Portable Bawaan: Laptop dapat langsung dijadikan pemancar WiFi mandiri (SSID: SISKEDIK HOTSPOT, Sandi: 12345678) jika di sekolah tidak ada router WiFi.")
add_bullet("Cetak Lembar Panduan Masuk Portal A4 Siap Tempel: Berisi Dual QR Code berdampingan (QR 1 untuk auto-connect WiFi tanpa ketik password + QR 2 untuk langsung membuka portal web).")

add_heading_2("2.4. Tiga Portal Mandiri Berbasis Peran (Multi-Role Portals)")
add_bullet("Portal Kelas (Wali Kelas & Guru): Memungkinkan guru mengabsen kelas masing-masing lewat smartphone, input presensi manual (Sakit, Izin, Alpha), serta mengunduh format Excel data siswa.")
add_bullet("Portal Peserta Didik: Siswa login menggunakan nomor NISN dan tanggal lahir untuk melihat riwayat kehadiran mereka sendiri secara transparan.")
add_bullet("Portal Guru: Akses login mandiri untuk pendidik dengan NIP/Nomor Identitas dan kata sandi.")

add_heading_2("2.5. Rekapitulasi Kehadiran 3-in-1 Berbasis Tab & Cetak Kop Resmi")
add_bullet("Tab 1: Rekap Harian — Menampilkan daftar kehadiran harian lengkap dengan jam datang, jam pulang, status hadir, terlambat, dan jumlah total.")
add_bullet("Tab 2: Rekap Bulanan Matriks (Kalender 1 s.d 31 Hari) — Tabel matriks kalender satu bulan penuh dengan tanda centang (✔), sakit (S), izin (I), alpha (A), serta penghitungan persentase kehadiran otomatis.")
add_bullet("Tab 3: Rekap Semester — Evaluasi akumulasi kehadiran peserta didik selama satu semester penuh (Ganjil / Genap).")
add_bullet("Cetak Resmi Berstandar Kemdikbud / Kemenag: Lembar laporan otomatis dilengkapi Kop Surat resmi garis ganda tebal-tipis, logo sekolah, serta kolom tanda tangan Kepala Sekolah dan Wali Kelas (Print/PDF).")

add_heading_2("2.6. Manajemen Data Master Sekolah Lengkap")
add_bullet("Data Sekolah: Nama sekolah, NPSN, alamat, nama Kepala Sekolah & nomor identitas (pilihan NIP/NIK/NPSN/NIS), dan upload logo resmi.")
add_bullet("Dukungan Seluruh Jenjang: PAUD/TAUD (Kelompok A-B), SD/MI (Kelas 1-6), SMP/MTs (Kelas 7-9 / 1-3), dan SMA/SMK/MA (Kelas 10-12 / 1-3).")
add_bullet("Data Peserta Didik & Guru: Form tambah manual, import data masal dari file Excel, download format template Excel resmi, dan export database ke Excel.")
add_bullet("Manajemen Kelas & Rombel: Penugasan wali kelas, pengaturan anggota rombongan belajar, dan fitur kenaikan kelas / mutasi siswa.")

add_heading_2("2.7. Keamanan Data & Brankas Mandiri")
add_bullet("Basis data SQLite dengan mode Write-Ahead Logging (WAL) dan busy timeout untuk menangani akses konkuren puluhan kelas secara bersamaan tanpa locking.")
add_bullet("Folder penyimpanan data terisolasi di data/ yang tidak akan terhapus atau tertimpa saat aplikasi diperbarui.")
add_bullet("Fitur Backup & Restore Satu Paket ZIP instan serta sinkronisasi pencadangan ke Google Drive sekolah.")
add_bullet("Pengaturan Autostart saat Windows booting dan mode latar belakang System Tray.")
add_bullet("Sistem lisensi resmi WanDrone APP terikat Hardware ID (Machine Lock).")

add_callout(
    "Data absensi, foto wajah, dan logo sekolah tersimpan aman di folder data/ laptop sekolah Anda. Tidak ada data pribadi siswa yang bocor ke server pihak ketiga atau internet.",
    "JAMINAN PRIVASI DATA"
)

# Section 3: Spesifikasi Teknis
add_heading_1("3. Spesifikasi Teknis & Kebutuhan Perangkat")
add_bullet("Sistem Operasi: Windows 10 atau Windows 11 (64-bit).", "OS Server: ")
add_bullet("Minimal Intel Celeron N4020 / Core i3 / AMD Ryzen 3, RAM 4 GB (disarankan 8 GB), ruang disk kosong 2 GB.", "Spesifikasi Laptop/PC Server: ")
add_bullet("Webcam internal laptop atau webcam USB eksternal resolusi minimal 720p / 1080p.", "Perangkat Kamera: ")
add_bullet("Router WiFi lokal ATAU Hotspot built-in laptop (tidak membutuhkan internet untuk presensi).", "Konektivitas: ")
add_bullet("Semua jenis smartphone Android / iPhone / Laptop dengan browser Google Chrome, Microsoft Edge, atau Safari.", "Perangkat Klien (Guru/Siswa): ")

# Section 4: Panduan Pengoperasian
add_heading_1("4. Panduan Ringkas Pengoperasian")
add_paragraph("Aplikasi dilengkapi file peluncur instan (.bat) di folder utama:")
add_bullet("Jalankan_SISKEDIK.bat — Membuka antarmuka desktop utama dan mengaktifkan server lokal.")
add_bullet("Jalankan_SISKEDIK_Tray.bat — Menjalankan aplikasi hening di System Tray (sudut kanan bawah taskbar Windows).")
add_bullet("Jalankan_Server_Only.bat — Mode server murni untuk difungsikan sebagai stasiun server WiFi.")

add_heading_2("Akun & Kredensial Default (Bawaan):")
table_acc = doc.add_table(rows=4, cols=3)
table_acc.alignment = WD_TABLE_ALIGNMENT.CENTER
table_acc.style = 'Table Grid'
acc_data = [
    ("Peran", "Username", "Password Default"),
    ("Administrator", "admin", "admin123"),
    ("Portal Guru", "NIP / Nama Guru", "123456"),
    ("Portal Siswa", "Nomor NISN Siswa", "Tanggal Lahir (YYYY-MM-DD)")
]
for i, row in enumerate(acc_data):
    for j, val in enumerate(row):
        c = table_acc.cell(i, j)
        c.paragraphs[0].text = val
        if i == 0:
            c.paragraphs[0].runs[0].font.bold = True

doc.add_paragraph().paragraph_format.space_after = Pt(10)

# Section 5: Tanya Jawab (FAQ)
add_heading_1("5. Frequently Asked Questions (FAQ)")

add_paragraph("Q: Apakah presensi wajah memerlukan koneksi internet aktif?", bold_prefix="")
add_paragraph("A: Tidak. Pengenalan wajah AI beroperasi 100% secara offline di komputer lokal sekolah Anda.", italic=True)

add_paragraph("Q: Apakah nomor WhatsApp sekolah aman dari banned saat kirim notifikasi massal?", bold_prefix="")
add_paragraph("A: Sangat aman. Sistem dilengkapi antrean pengiriman dinamis 3-7 detik per pesan sehingga menyerupai interaksi manusia alami.", italic=True)

add_paragraph("Q: Bagaimana cara guru mengabsen jika sedang berada di kelas?", bold_prefix="")
add_paragraph("A: Guru cukup membuka browser di HP, masuk ke Portal Kelas yang tersambung ke WiFi server SISKEDIK, lalu mengabsen siswa secara manual atau melalui daftar rombel.", italic=True)

add_paragraph("Q: Bagaimana cara mendapatkan lisensi resmi dan bantuan instalasi?", bold_prefix="")
add_paragraph("A: Hubungi langsung nomor WhatsApp WanDrone APP di 085175009498 untuk aktivasi lisensi, konsultasi teknis, dan pendampingan remote.", italic=True)

# Save Document
doc_path = base_dir / "Backup_Informasi_Web_SISKEDIK.docx"
doc.save(str(doc_path))
print(f"[OK] Backup_Informasi_Web_SISKEDIK.docx generated successfully ({os.path.getsize(doc_path)} bytes)!")
