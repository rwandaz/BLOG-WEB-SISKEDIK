import os
import base64
from pathlib import Path
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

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

# Build Core Body HTML (Professional & Concise)
def generate_body(is_xml=False):
    amp = "&amp;" if is_xml else "&"
    wa_order_url = f"https://api.whatsapp.com/send?phone={WHATSAPP_NUMBER}{amp}text=Halo%20WanDrone%20APP%2C%20saya%20ingin%20konsultasi%20pemesanan%20Aplikasi%20SISKEDIK%20untuk%20sekolah%20kami."
    
    def get_img(k, local_name):
        if is_xml:
            return b64_imgs.get(k, f"./screenshots_optimized/{local_name}")
        return f"./screenshots_optimized/{local_name}"

    html = f"""
<!-- STICKY HEADER / NAVIGATION -->
<header class='fixed top-0 left-0 right-0 z-50 transition-all duration-300 glass-nav-light' id='main-header'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='flex items-center justify-between h-16 sm:h-20'>
      <!-- Brand Logo & Name -->
      <a class='flex items-center gap-3 group' href='#'>
        <div class='w-10 h-10 sm:w-12 sm:h-12 rounded-2xl bg-gradient-to-tr from-sky-600 to-cyan-600 flex items-center justify-center text-white shadow-md shadow-sky-600/20 group-hover:scale-105 transition-transform'>
          <i class='fa-solid fa-graduation-cap text-lg sm:text-2xl'></i>
        </div>
        <div class='flex flex-col'>
          <span class='font-heading text-lg sm:text-2xl font-black tracking-tight text-slate-900 leading-none group-hover:text-sky-600 transition-colors'>
            SISKEDIK <span class='text-sky-600'>APP</span>
          </span>
          <span class='text-[10px] sm:text-xs font-mono text-slate-500 tracking-wider uppercase mt-0.5'>
            WanDrone APP
          </span>
        </div>
      </a>

      <!-- Desktop Navigation Links -->
      <nav class='hidden lg:flex items-center gap-8 font-medium text-sm text-slate-600'>
        <a class='hover:text-sky-600 transition-colors' href='#fitur'>Fitur</a>
        <a class='hover:text-sky-600 transition-colors' href='#showcase'>Antarmuka</a>
        <a class='hover:text-sky-600 transition-colors' href='#cara-kerja'>Alur Kerja</a>
        <a class='hover:text-sky-600 transition-colors' href='#jenjang'>Jenjang</a>
        <a class='hover:text-sky-600 transition-colors' href='#unduh'>Unduh</a>
        <a class='hover:text-sky-600 transition-colors' href='#faq'>FAQ</a>
      </nav>

      <!-- Header CTA Actions -->
      <div class='hidden sm:flex items-center gap-3'>
        <a class='inline-flex items-center gap-2 px-4 py-2.5 rounded-full bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold text-xs sm:text-sm border border-slate-300 transition-all' href='{DOWNLOAD_URL}' target='_blank'>
          <i class='fa-brands fa-google-drive text-amber-500 text-sm'></i>
          <span>Unduh</span>
        </a>
        <a class='inline-flex items-center gap-2 px-5 py-2.5 rounded-full bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs sm:text-sm shadow-md shadow-emerald-600/20 hover:shadow-lg transition-all active:scale-95' href='{wa_order_url}' target='_blank'>
          <i class='fa-brands fa-whatsapp text-base'></i>
          <span>Hubungi Kami</span>
        </a>
      </div>

      <!-- Mobile Hamburger Button -->
      <div class='flex lg:hidden items-center'>
        <button aria-label='Menu' class='p-2.5 rounded-xl text-slate-700 hover:bg-slate-100 focus:outline-none' id='menu-toggle'>
          <i class='fa-solid fa-bars text-xl'></i>
        </button>
      </div>
    </div>
  </div>

  <!-- Mobile Drawer Menu -->
  <div class='hidden lg:hidden bg-white border-b border-slate-200 px-4 pt-3 pb-6 space-y-2 shadow-xl' id='mobile-menu'>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#fitur'>Fitur</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#showcase'>Antarmuka</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#cara-kerja'>Alur Kerja</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#jenjang'>Jenjang Pendidikan</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#unduh'>Unduh Aplikasi</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#faq'>FAQ</a>
    <div class='pt-2 space-y-2'>
      <a class='w-full py-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold text-sm text-center flex items-center justify-center gap-2 border border-slate-300' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-base'></i>
        <span>Unduh Aplikasi</span>
      </a>
      <a class='w-full py-3 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-sm text-center flex items-center justify-center gap-2 shadow-md shadow-emerald-600/20' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-lg'></i>
        <span>Hubungi Kami</span>
      </a>
    </div>
  </div>
</header>

<!-- HERO SECTION -->
<section class='pt-28 sm:pt-36 pb-16 sm:pb-24 relative overflow-hidden bg-gradient-to-b from-sky-50/60 via-white to-slate-50'>
  <div class='absolute top-10 left-1/2 -translate-x-1/2 w-[650px] h-[350px] bg-sky-200/30 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  <div class='absolute top-40 right-10 w-[300px] h-[300px] bg-cyan-100/40 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  
  <div class='max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 text-center'>
    <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-sky-100/80 border border-sky-200 text-sky-900 text-xs font-semibold mb-5 shadow-sm'>
      <span class='w-2 h-2 rounded-full bg-emerald-500 animate-pulse'></span>
      <span>Sistem Presensi AI &amp; Jaringan Lokal Mandiri</span>
    </div>

    <h1 class='font-heading text-3xl sm:text-5xl lg:text-6xl font-black text-slate-900 tracking-tight leading-[1.15] mb-5'>
      SISKEDIK <br class='hidden sm:block'/>
      <span class='text-transparent bg-clip-text bg-gradient-to-r from-sky-600 via-cyan-600 to-teal-500'>
        Sistem Kehadiran Peserta Didik
      </span>
    </h1>

    <p class='text-slate-600 text-base sm:text-lg leading-relaxed mb-8 max-w-2xl mx-auto'>
      Presensi cerdas berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, serta rekapitulasi otomatis berstandar Kemdikbud &amp; Kemenag.
    </p>

    <!-- Key Metrics / Pillars -->
    <div class='grid grid-cols-2 sm:grid-cols-4 gap-3 mb-10 max-w-3xl mx-auto text-left'>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-8 h-8 rounded-lg bg-sky-100 text-sky-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-camera text-sm'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Face Recognition AI</span>
          <span class='text-[11px] text-slate-500'>Akurasi Tinggi &amp; Offline</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-8 h-8 rounded-lg bg-emerald-100 text-emerald-600 flex items-center justify-center shrink-0'>
          <i class='fa-brands fa-whatsapp text-base'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>WhatsApp Gateway</span>
          <span class='text-[11px] text-slate-500'>Notifikasi Instan ke Wali</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-8 h-8 rounded-lg bg-cyan-100 text-cyan-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-wifi text-sm'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Portal Lokal WiFi</span>
          <span class='text-[11px] text-slate-500'>Akses Multi-Perangkat</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white border border-slate-200 shadow-sm flex items-start gap-3'>
        <div class='w-8 h-8 rounded-lg bg-indigo-100 text-indigo-600 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-file-invoice text-sm'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Rekapitulasi Resmi</span>
          <span class='text-[11px] text-slate-500'>Standar Dinas Terpadu</span>
        </div>
      </div>
    </div>

    <!-- CTA Buttons -->
    <div class='flex flex-col sm:flex-row items-center justify-center gap-3.5 mb-12'>
      <a class='w-full sm:w-auto px-7 py-3.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-sm sm:text-base shadow-md shadow-emerald-600/20 hover:shadow-lg transition-all flex items-center justify-center gap-2.5 active:scale-95' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-lg'></i>
        <span>Hubungi Kami</span>
      </a>
      <a class='w-full sm:w-auto px-7 py-3.5 rounded-xl bg-white hover:bg-slate-50 text-slate-800 font-semibold text-sm sm:text-base border border-slate-300 shadow-sm hover:shadow transition-all flex items-center justify-center gap-2.5 active:scale-95' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-lg'></i>
        <span>Unduh Installer</span>
      </a>
    </div>

    <!-- Dashboard Preview -->
    <div class='relative max-w-5xl mx-auto rounded-3xl p-2 sm:p-3 bg-gradient-to-b from-sky-200/50 to-slate-200/30 shadow-2xl border border-white/60'>
      <div class='rounded-2xl overflow-hidden bg-slate-900 border border-slate-200/80 shadow-inner group'>
        <img alt='Dashboard SISKEDIK' class='w-full h-auto object-cover group-hover:scale-[1.01] transition-transform duration-500' src='{get_img("dashboard", "02_dashboard_statistik.webp")}'/>
      </div>
      <div class='absolute -bottom-4 left-1/2 -translate-x-1/2 bg-white/95 backdrop-blur-md px-4 py-1.5 rounded-full border border-slate-200 text-[11px] font-mono text-slate-600 shadow-md flex items-center gap-2'>
        <span class='w-2 h-2 rounded-full bg-emerald-500'></span>
        <span>Dashboard Administrator SISKEDIK</span>
      </div>
    </div>
  </div>
</section>

<!-- SHOWCASE SECTION -->
<section class='py-16 sm:py-20 bg-white border-y border-slate-200' id='showcase'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-12'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-sky-100 text-sky-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-solid fa-display'></i>
        <span>Antarmuka Sistem</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-3'>
        Tampilan Nyata Aplikasi
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Desain profesional, bersih, dan intuitif untuk kebutuhan staf, guru, dan siswa.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6'>
      
      <!-- Card 1 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Presensi Wajah' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("presensi_wajah", "03_presensi_wajah_ai.webp")}'/>
          <span class='absolute top-3 left-3 bg-sky-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            AI Face Recognition
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>1. Presensi Wajah Real-Time</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Deteksi wajah instan secara offline dengan respons audio alami dan verifikasi otomatis tanpa ketergantungan internet.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-sky-700 font-semibold'>
            <span><i class='fa-solid fa-volume-high mr-1'></i> Audio Sapaan</span>
            <span><i class='fa-solid fa-video mr-1'></i> Kamera Fleksibel</span>
          </div>
        </div>
      </div>

      <!-- Card 2 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Rekapitulasi' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("rekapitulasi", "04_rekapitulasi_terpadu.webp")}'/>
          <span class='absolute top-3 left-3 bg-emerald-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            Rekap &amp; Matriks
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>2. Rekapitulasi 3-in-1 &amp; Cetak Resmi</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Laporan kehadiran harian, matriks bulanan 1–31 hari, dan rekap semester siap cetak berstandar dinas pendidikan.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-emerald-700 font-semibold'>
            <span><i class='fa-solid fa-table-cells mr-1'></i> Matriks 31 Hari</span>
            <span><i class='fa-solid fa-print mr-1'></i> Format Kemdikbud</span>
          </div>
        </div>
      </div>

      <!-- Card 3 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Portal Jaringan' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("portal_jaringan", "05_portal_jaringan_wifi.webp")}'/>
          <span class='absolute top-3 left-3 bg-cyan-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            Jaringan &amp; QR
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>3. Portal Jaringan &amp; Panduan Dual QR</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Manajemen jaringan lokal mandiri dengan poster A4 berisi QR Code WiFi dan link portal untuk kemudahan akses.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-cyan-700 font-semibold'>
            <span><i class='fa-solid fa-qrcode mr-1'></i> Dual QR Code</span>
            <span><i class='fa-solid fa-tower-broadcast mr-1'></i> Hotspot Mandiri</span>
          </div>
        </div>
      </div>

      <!-- Card 4 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='WhatsApp Gateway' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("whatsapp", "06_whatsapp_gateway.webp")}'/>
          <span class='absolute top-3 left-3 bg-emerald-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            WhatsApp Gateway
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>4. Integrasi WhatsApp Gateway</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Pengiriman notifikasi otomatis kehadiran siswa ke wali murid dengan sistem antrean dinamis yang aman.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-emerald-700 font-semibold'>
            <span><i class='fa-solid fa-shield-halved mr-1'></i> Proteksi Antrean</span>
            <span><i class='fa-solid fa-bullhorn mr-1'></i> Broadcast Masal</span>
          </div>
        </div>
      </div>

      <!-- Card 5 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Data Siswa' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("peserta_didik", "07_peserta_didik.webp")}'/>
          <span class='absolute top-3 left-3 bg-amber-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            Sinkronisasi Data
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>5. Manajemen Data &amp; Integrasi Excel</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Pengelolaan data siswa dan tenaga pendidik dengan dukungan impor dan ekspor format lembar kerja Excel.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-amber-700 font-semibold'>
            <span><i class='fa-solid fa-file-excel mr-1'></i> Format Excel</span>
            <span><i class='fa-solid fa-users mr-1'></i> Multi-Rombel</span>
          </div>
        </div>
      </div>

      <!-- Card 6 -->
      <div class='light-card rounded-2xl overflow-hidden flex flex-col'>
        <div class='relative overflow-hidden bg-slate-100 border-b border-slate-100 aspect-video group'>
          <img alt='Portal Mobile' class='w-full h-full object-cover group-hover:scale-105 transition-transform duration-300' src='{get_img("portal_mobile", "13_portal_mobile_menu.webp")}'/>
          <span class='absolute top-3 left-3 bg-purple-600 text-white text-[10px] font-bold px-2 py-0.5 rounded shadow-sm'>
            Mobile Ready
          </span>
        </div>
        <div class='p-5 flex-1 flex flex-col justify-between'>
          <div>
            <h3 class='font-heading font-bold text-base text-slate-900 mb-1.5'>6. Portal Mobile Guru &amp; Siswa</h3>
            <p class='text-xs text-slate-600 leading-relaxed mb-3'>
              Akses fleksibel melalui peramban ponsel pintar tanpa memerlukan instalasi aplikasi tambahan pada perangkat.
            </p>
          </div>
          <div class='pt-2.5 border-t border-slate-100 flex items-center justify-between text-[11px] text-purple-700 font-semibold'>
            <span><i class='fa-solid fa-mobile mr-1'></i> Peramban Ponsel</span>
            <span><i class='fa-solid fa-id-card mr-1'></i> Login NISN</span>
          </div>
        </div>
      </div>

    </div>
  </div>
</section>

<!-- FITUR UNGGULAN SECTION -->
<section class='py-16 sm:py-20 bg-slate-50' id='fitur'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-12'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-solid fa-bolt'></i>
        <span>Keunggulan Utama</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-3'>
        Fitur Utama SISKEDIK
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Dirancang komprehensif untuk mendukung efisiensi manajemen kehadiran sekolah.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-5'>
      
      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-sky-100 text-sky-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-server'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Server Lokal Mandiri</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Kedaulatan data penuh pada komputer sekolah tanpa biaya langganan awan berkala.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-cyan-100 text-cyan-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-wifi'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Hotspot Terintegrasi</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Dapat memancarkan jaringan nirkabel lokal mandiri saat router eksternal tidak tersedia.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-emerald-100 text-emerald-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-brands fa-whatsapp text-xl'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Notifikasi Otomatis</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Laporan kehadiran siswa terkirim langsung ke perangkat wali murid secara real-time.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-indigo-100 text-indigo-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-file-pdf'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Kop Laporan Resmi</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Otomasi kop surat resmi dinas lengkap dengan kolom validasi pimpinan lembaga.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-amber-100 text-amber-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-file-excel'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Pengelolaan Data Excel</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Efisiensi administrasi melalui sinkronisasi massal data siswa dan staf pendidik.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-rose-100 text-rose-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-shield-halved'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Perlindungan Data</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Struktur direktori aman yang terlindung dari risiko terhapus saat pembaruan sistem.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-teal-100 text-teal-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-cloud-arrow-up'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Pencadangan Terpadu</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Keamanan data berlapis melalui backup arsip ZIP lokal dan integrasi Google Drive.
        </p>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <div class='w-10 h-10 rounded-xl bg-purple-100 text-purple-600 flex items-center justify-center text-lg mb-3.5'>
          <i class='fa-solid fa-clock-rotate-left'></i>
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Operasional Efisien</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Berjalan hening di latar belakang sistem dengan opsi aktif otomatis saat komputer hidup.
        </p>
      </div>

    </div>
  </div>
</section>

<!-- ALUR KERJA SECTION -->
<section class='py-16 sm:py-20 bg-white border-b border-slate-200' id='cara-kerja'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-12'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-cyan-100 text-cyan-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-solid fa-diagram-project'></i>
        <span>Alur Kerja</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-3'>
        Empat Tahap Pengoperasian
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Proses implementasi terstruktur dan mudah dioperasikan oleh staf administrasi.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-4 gap-6'>
      <div class='p-5 rounded-2xl bg-slate-50 border border-slate-200 text-center flex flex-col items-center'>
        <div class='w-12 h-12 rounded-xl bg-sky-600 text-white flex items-center justify-center text-lg font-bold shadow-md mb-3.5'>
          1
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Setup &amp; Impor Data</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Instalasi aplikasi dan impor data pokok sekolah, guru, dan peserta didik via Excel.
        </p>
      </div>

      <div class='p-5 rounded-2xl bg-slate-50 border border-slate-200 text-center flex flex-col items-center'>
        <div class='w-12 h-12 rounded-xl bg-cyan-600 text-white flex items-center justify-center text-lg font-bold shadow-md mb-3.5'>
          2
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Registrasi Wajah</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Perekaman sampel wajah siswa melalui webcam dengan enkripsi vektor offline.
        </p>
      </div>

      <div class='p-5 rounded-2xl bg-slate-50 border border-slate-200 text-center flex flex-col items-center'>
        <div class='w-12 h-12 rounded-xl bg-emerald-600 text-white flex items-center justify-center text-lg font-bold shadow-md mb-3.5'>
          3
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Presensi Harian</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Scan kehadiran otomatis dengan audio konfirmasi dan notifikasi WhatsApp ke wali.
        </p>
      </div>

      <div class='p-5 rounded-2xl bg-slate-50 border border-slate-200 text-center flex flex-col items-center'>
        <div class='w-12 h-12 rounded-xl bg-indigo-600 text-white flex items-center justify-center text-lg font-bold shadow-md mb-3.5'>
          4
        </div>
        <h3 class='font-heading font-bold text-sm text-slate-900 mb-1.5'>Rekap &amp; Cetak</h3>
        <p class='text-xs text-slate-600 leading-relaxed'>
          Generasi laporan kehadiran harian, bulanan matriks, dan semester ber-kop resmi.
        </p>
      </div>
    </div>
  </div>
</section>

<!-- DUKUNGAN JENJANG SEKOLAH -->
<section class='py-16 sm:py-20 bg-slate-50' id='jenjang'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-2xl mx-auto mb-12'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-purple-100 text-purple-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-solid fa-school'></i>
        <span>Dukungan Jenjang</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-3'>
        Mendukung Berbagai Jenjang Pendidikan
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Struktur kelas dan format laporan terintegrasi sesuai regulasi pendidikan di Indonesia.
      </p>
    </div>

    <div class='grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5'>
      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <span class='text-[10px] font-mono font-bold text-sky-600 uppercase tracking-wider block mb-1.5'>Pendidikan Dini</span>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>PAUD, TAUD &amp; RA</h3>
        <ul class='space-y-1.5 text-xs text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Rombel Kelompok A &amp; B</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Presensi ramah anak</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Laporan instan ke wali</li>
        </ul>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <span class='text-[10px] font-mono font-bold text-cyan-600 uppercase tracking-wider block mb-1.5'>Pendidikan Dasar</span>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>SD &amp; MI</h3>
        <ul class='space-y-1.5 text-xs text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Format Kelas 1 s.d 6</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Matriks bulanan rapor</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Akses wali kelas per rombel</li>
        </ul>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <span class='text-[10px] font-mono font-bold text-indigo-600 uppercase tracking-wider block mb-1.5'>Menengah Pertama</span>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>SMP &amp; MTs</h3>
        <ul class='space-y-1.5 text-xs text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Format Kelas 7, 8, 9</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Pemantauan keterlambatan</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Portal siswa via NISN</li>
        </ul>
      </div>

      <div class='light-card p-5 rounded-2xl bg-white border border-slate-200'>
        <span class='text-[10px] font-mono font-bold text-purple-600 uppercase tracking-wider block mb-1.5'>Menengah Atas / Kejuruan</span>
        <h3 class='font-heading font-bold text-base text-slate-900 mb-2'>SMA, SMK &amp; MA</h3>
        <ul class='space-y-1.5 text-xs text-slate-600'>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Format Kelas 10, 11, 12</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Dukungan multi-titik scan</li>
          <li class='flex items-center gap-2'><i class='fa-solid fa-check text-emerald-500'></i> Evaluasi kehadiran semester</li>
        </ul>
      </div>
    </div>
  </div>
</section>

<!-- DOWNLOAD SECTION -->
<section class='py-16 sm:py-20 bg-gradient-to-b from-white via-sky-50/40 to-white' id='unduh'>
  <div class='max-w-4xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='light-card rounded-3xl p-6 sm:p-10 bg-white border border-slate-200 shadow-lg'>
      <div class='text-center max-w-xl mx-auto mb-8'>
        <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
          <i class='fa-brands fa-google-drive'></i>
          <span>Unduh Aplikasi</span>
        </div>
        <h2 class='font-heading text-2xl sm:text-3xl font-black text-slate-900 tracking-tight mb-2.5'>
          Unduh SISKEDIK
        </h2>
        <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
          Paket instalasi resmi untuk sistem operasi Windows (x64).
        </p>
      </div>

      <div class='bg-slate-50 border border-slate-200 rounded-2xl p-5 sm:p-7 mb-6'>
        <div class='flex flex-col sm:flex-row items-center justify-between gap-5'>
          <div class='flex items-center gap-4 text-center sm:text-left'>
            <div class='w-12 h-12 rounded-xl bg-amber-100 text-amber-600 flex items-center justify-center text-2xl shrink-0'>
              <i class='fa-brands fa-google-drive'></i>
            </div>
            <div>
              <h4 class='font-heading font-bold text-sm sm:text-base text-slate-900'>Installer SISKEDIK</h4>
              <p class='text-[11px] text-slate-500 font-mono'>Platform: Windows 10 / 11 (64-bit)</p>
              <div class='flex flex-wrap items-center justify-center sm:justify-start gap-3 mt-1.5 text-xs text-slate-600'>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Bebas Biaya Bulanan</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Server Lokal Mandiri</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Bergaransi &amp; Teruji</span>
              </div>
            </div>
          </div>
          <a class='w-full sm:w-auto px-6 py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-semibold text-xs sm:text-sm shadow-md shadow-sky-600/20 hover:shadow transition-all flex items-center justify-center gap-2 active:scale-95 shrink-0' href='{DOWNLOAD_URL}' target='_blank'>
            <i class='fa-solid fa-download'></i>
            <span>Unduh Aplikasi</span>
          </a>
        </div>
      </div>

      <div class='grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs text-slate-600 pt-3 border-t border-slate-200 text-center sm:text-left'>
        <div class='flex items-center justify-center sm:justify-start gap-2'>
          <i class='fa-brands fa-windows text-sky-600'></i>
          <span><b>OS:</b> Windows 10 / 11 (64-bit)</span>
        </div>
        <div class='flex items-center justify-center sm:justify-start gap-2'>
          <i class='fa-solid fa-microchip text-sky-600'></i>
          <span><b>CPU:</b> Min. Celeron / Core i3, RAM 4GB</span>
        </div>
        <div class='flex items-center justify-center sm:justify-start gap-2'>
          <i class='fa-solid fa-camera text-sky-600'></i>
          <span><b>Kamera:</b> Webcam USB / Internal 720p</span>
        </div>
      </div>
    </div>
  </div>
</section>

<!-- FORM PEMESANAN WHATSAPP SECTION -->
<section class='py-16 sm:py-20 bg-white border-t border-slate-200' id='konsultasi'>
  <div class='max-w-3xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-xl mx-auto mb-10'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-brands fa-whatsapp'></i>
        <span>Pemesanan &amp; Konsultasi</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-3xl font-extrabold text-slate-900 tracking-tight mb-2.5'>
        Konsultasi &amp; Pemesanan
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Lengkapi formulir berikut untuk informasi lisensi dan implementasi di sekolah Anda.
      </p>
    </div>

    <!-- Interactive Form -->
    <div class='light-card rounded-2xl p-6 sm:p-8 bg-slate-50 border border-slate-200 shadow-md' id='form-konsultasi-section'>
      <form class='space-y-4' id='order-form'>
        <div class='grid grid-cols-1 sm:grid-cols-2 gap-4'>
          <div>
            <label class='block text-xs font-semibold text-slate-700 uppercase tracking-wider mb-1.5' for='order-name'>
              Nama Lengkap *
            </label>
            <input class='w-full px-3.5 py-2.5 rounded-lg border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-name' placeholder='Nama Anda' required='required' type='text'/>
          </div>
          <div>
            <label class='block text-xs font-semibold text-slate-700 uppercase tracking-wider mb-1.5' for='order-school'>
              Instansi / Sekolah *
            </label>
            <input class='w-full px-3.5 py-2.5 rounded-lg border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-school' placeholder='Nama Sekolah' required='required' type='text'/>
          </div>
        </div>

        <div class='grid grid-cols-1 sm:grid-cols-2 gap-4'>
          <div>
            <label class='block text-xs font-semibold text-slate-700 uppercase tracking-wider mb-1.5' for='order-level'>
              Jenjang Pendidikan *
            </label>
            <select class='w-full px-3.5 py-2.5 rounded-lg border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-level'>
              <option value='PAUD/TAUD'>PAUD / TAUD / RA</option>
              <option value='SD/MI'>SD / MI</option>
              <option selected='selected' value='SMP/MTs'>SMP / MTs</option>
              <option value='SMA/SMK/MA'>SMA / SMK / MA</option>
              <option value='Pesantren/Yayasan'>Pesantren / Yayasan</option>
            </select>
          </div>
          <div>
            <label class='block text-xs font-semibold text-slate-700 uppercase tracking-wider mb-1.5' for='order-students'>
              Jumlah Peserta Didik
            </label>
            <select class='w-full px-3.5 py-2.5 rounded-lg border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white' id='order-students'>
              <option value='Kurang dari 100 Siswa'>&lt; 100 Siswa</option>
              <option selected='selected' value='100 - 300 Siswa'>100 - 300 Siswa</option>
              <option value='300 - 600 Siswa'>300 - 600 Siswa</option>
              <option value='Lebih dari 600 Siswa'>&gt; 600 Siswa</option>
            </select>
          </div>
        </div>

        <div>
          <label class='block text-xs font-semibold text-slate-700 uppercase tracking-wider mb-1.5' for='order-notes'>
            Catatan Kebutuhan (Opsional)
          </label>
          <textarea class='w-full px-3.5 py-2.5 rounded-lg border border-slate-200 text-sm focus:outline-none focus:border-sky-500 focus:ring-2 focus:ring-sky-100 bg-white resize-y' id='order-notes' placeholder='Tuliskan kebutuhan khusus atau pertanyaan Anda...' rows='2'></textarea>
        </div>

        <button class='w-full py-3.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-sm shadow-md shadow-emerald-600/20 hover:shadow transition-all flex items-center justify-center gap-2 active:scale-95' type='submit'>
          <i class='fa-brands fa-whatsapp text-lg'></i>
          <span>Kirim via WhatsApp</span>
        </button>
      </form>
    </div>
  </div>
</section>

<!-- FAQ SECTION -->
<section class='py-16 sm:py-20 bg-slate-50 border-t border-slate-200' id='faq'>
  <div class='max-w-3xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='text-center max-w-xl mx-auto mb-10'>
      <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-slate-200 text-slate-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
        <i class='fa-solid fa-circle-question'></i>
        <span>Tanya Jawab</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-3xl font-extrabold text-slate-900 tracking-tight mb-2.5'>
        Pertanyaan Umum
      </h2>
      <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
        Informasi seputar penggunaan, infrastruktur jaringan, dan lisensi.
      </p>
    </div>

    <div class='space-y-3.5'>
      
      <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
          <span>Apakah presensi wajah membutuhkan akses internet?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
          Tidak. Sistem pengenalan wajah AI beroperasi sepenuhnya secara offline di komputer lokal tanpa transmisi data wajah ke internet.
        </div>
      </div>

      <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
          <span>Bagaimana akses smartphone guru dan siswa dilakukan?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
          Akses dilakukan melalui peramban web pada smartphone yang terhubung ke jaringan WiFi atau Hotspot lokal server tanpa instalasi aplikasi tambahan.
        </div>
      </div>

      <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
          <span>Bagaimana jika sekolah tidak memiliki infrastruktur router WiFi?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
          Komputer server dapat mengaktifkan fitur Hotspot Portable bawaan langsung dari aplikasi untuk menyediakan akses mandiri bagi perangkat di sekitar.
        </div>
      </div>

      <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
          <span>Apakah pengiriman notifikasi WhatsApp massal aman dari pemblokiran?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
          Aman. Antrean pesan diproses secara dinamis dengan interval 3 hingga 7 detik per pengiriman untuk menjaga keamanan akun WhatsApp sekolah.
        </div>
      </div>

      <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
        <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
          <span>Apakah data sekolah aman saat dilakukan pembaruan sistem?</span>
          <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
        </button>
        <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
          Sangat aman. Database SQLite, foto wajah, dan logo tersimpan di direktori persisten khusus yang tidak terhapus saat pembaruan aplikasi.
        </div>
      </div>

    </div>
  </div>
</section>

<!-- FOOTER -->
<footer class='bg-slate-900 text-white pt-14 pb-10 border-t border-slate-800'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='grid grid-cols-1 md:grid-cols-4 gap-8 mb-10'>
      
      <div class='md:col-span-2'>
        <div class='flex items-center gap-3 mb-3'>
          <div class='w-9 h-9 rounded-xl bg-sky-600 flex items-center justify-center text-white'>
            <i class='fa-solid fa-graduation-cap text-lg'></i>
          </div>
          <div>
            <span class='font-heading text-lg font-black text-white block'>SISKEDIK</span>
            <span class='text-[11px] font-mono text-slate-400'>WanDrone APP</span>
          </div>
        </div>
        <p class='text-xs text-slate-400 max-w-md leading-relaxed mb-3'>
          Sistem kehadiran peserta didik berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berstandar dinas pendidikan.
        </p>
        <p class='text-[11px] text-slate-500 font-mono'>
          📍 WanDrone APP • Palembang, Indonesia
        </p>
      </div>

      <div>
        <h4 class='font-heading font-bold text-xs text-white mb-3.5 uppercase tracking-wider'>Navigasi</h4>
        <ul class='space-y-2 text-xs text-slate-400'>
          <li><a class='hover:text-sky-400 transition-colors' href='#fitur'>Fitur Utama</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#showcase'>Antarmuka</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#cara-kerja'>Alur Kerja</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#jenjang'>Jenjang Pendidikan</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='{DOWNLOAD_URL}' target='_blank'>Unduh Aplikasi</a></li>
        </ul>
      </div>

      <div>
        <h4 class='font-heading font-bold text-xs text-white mb-3.5 uppercase tracking-wider'>Kontak Resmi</h4>
        <p class='text-xs text-slate-400 mb-3'>
          Konsultasi lisensi dan pendampingan implementasi:
        </p>
        <a class='inline-flex items-center gap-2 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-xs shadow-sm transition-all' href='{wa_order_url}' target='_blank'>
          <i class='fa-brands fa-whatsapp text-sm'></i>
          <span>WhatsApp: {WHATSAPP_DISPLAY}</span>
        </a>
      </div>

    </div>

    <div class='border-t border-slate-800 pt-6 flex flex-col sm:flex-row items-center justify-between text-xs text-slate-500 gap-3'>
      <div>
        &#169; 2026 <b>SISKEDIK by WanDrone APP</b>. Hak Cipta Dilindungi.
      </div>
      <div class='flex items-center gap-3'>
        <a class='hover:text-slate-400' href='{REF_BLOG_URL}' target='_blank'>WanDrone Official</a>
        <span>•</span>
        <a class='hover:text-slate-400' href='{BLOG_URL}' target='_blank'>SISKEDIK Portal</a>
      </div>
    </div>
  </div>
</footer>

<!-- MOBILE STICKY BOTTOM BAR -->
<div class='lg:hidden fixed bottom-0 left-0 right-0 z-50 bg-white/95 backdrop-blur-md border-t border-slate-200 px-4 py-2.5 shadow-2xl flex items-center justify-between gap-3'>
  <div class='flex items-center gap-2'>
    <div class='w-8 h-8 rounded-lg bg-sky-600 text-white flex items-center justify-center text-sm shrink-0'>
      <i class='fa-solid fa-graduation-cap'></i>
    </div>
    <div>
      <span class='font-heading font-bold text-xs text-slate-900 block leading-tight'>SISKEDIK</span>
      <span class='text-[10px] text-emerald-600 font-semibold'>Respon Cepat</span>
    </div>
  </div>
  <div class='flex items-center gap-2'>
    <a class='min-h-[38px] px-3.5 py-1.5 rounded-lg bg-slate-100 text-slate-800 font-semibold text-xs flex items-center gap-1.5 border border-slate-300' href='{DOWNLOAD_URL}' target='_blank'>
      <i class='fa-brands fa-google-drive text-amber-500'></i>
      <span>Unduh</span>
    </a>
    <a class='min-h-[38px] px-3.5 py-1.5 rounded-lg bg-emerald-600 text-white font-semibold text-xs flex items-center gap-1.5 shadow-md shadow-emerald-600/20' href='{wa_order_url}' target='_blank'>
      <i class='fa-brands fa-whatsapp text-sm'></i>
      <span>Hubungi Kami</span>
    </a>
  </div>
</div>

<!-- FLOATING WHATSAPP BUTTON (DESKTOP) -->
<aside aria-label='WhatsApp' class='hidden lg:block fixed bottom-6 right-6 z-40'>
  <a class='w-13 h-13 p-3.5 rounded-full bg-emerald-600 hover:bg-emerald-700 text-white flex items-center justify-center text-2xl shadow-xl shadow-emerald-600/30 hover:scale-110 active:scale-95 transition-all relative' href='{wa_order_url}' target='_blank'>
    <i class='fa-brands fa-whatsapp'></i>
    <span class='absolute -top-0.5 -right-0.5 w-3 h-3 bg-red-500 rounded-full border-2 border-white'></span>
  </a>
</aside>
"""
    return html

# ------------------------------------------------------------------------------
# 1. Output review_halaman.html & index.html
# ------------------------------------------------------------------------------
print("[*] Generating review_halaman.html & index.html...")
review_html_template = """<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=5.0">
  <title>SISKEDIK — Sistem Kehadiran Peserta Didik</title>
  <meta name="description" content="Sistem presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berstandar dinas pendidikan.">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@400;500;600;700;800;900&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@500;700&display=swap" rel="stylesheet">
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    tailwind.config = {
      theme: {
        extend: {
          fontFamily: {
            heading: ['Outfit', 'sans-serif'],
            sans: ['Plus Jakarta Sans', 'sans-serif'],
            mono: ['JetBrains Mono', 'monospace'],
          },
          colors: {
            brand: {
              sky: '#0284c7',
              skyDark: '#0369a1',
              skyLight: '#e0f2fe',
              cyan: '#0891b2',
              wa: '#16a34a',
              waDark: '#15803d',
            }
          }
        }
      }
    };
  </script>
  <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">
  <style>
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
  </style>
</head>
<body class="bg-slate-50 text-slate-700 antialiased selection:bg-sky-100 selection:text-sky-900 pb-20 lg:pb-0">
__BODY_CONTENT__

<script>
  const CONFIG = {
    WHATSAPP_NUMBER: '__WA_NUMBER__',
    BRAND_NAME: 'SISKEDIK by WanDrone APP'
  };

  document.addEventListener('DOMContentLoaded', () => {
    // Mobile Drawer Navbar
    const menuToggle = document.getElementById('menu-toggle');
    const mobileMenu = document.getElementById('mobile-menu');
    const navLinks = document.querySelectorAll('.mobile-nav-link');
    const header = document.getElementById('main-header');

    if (menuToggle && mobileMenu) {
      menuToggle.addEventListener('click', () => {
        mobileMenu.classList.toggle('hidden');
      });

      navLinks.forEach(link => {
        link.addEventListener('click', () => {
          mobileMenu.classList.add('hidden');
        });
      });
    }

    window.addEventListener('scroll', () => {
      if (!header) return;
      if (window.scrollY > 20) {
        header.classList.add('shadow-md', 'bg-white/98');
      } else {
        header.classList.remove('shadow-md', 'bg-white/98');
      }
    });

    // Form Submission
    const form = document.getElementById('order-form');
    if (form) {
      form.addEventListener('submit', (e) => {
        e.preventDefault();
        const name = document.getElementById('order-name').value.trim();
        const school = document.getElementById('order-school').value.trim();
        const level = document.getElementById('order-level').value;
        const students = document.getElementById('order-students').value;
        const notes = document.getElementById('order-notes').value.trim();

        const message = `Halo WanDrone APP,\n` +
          `Saya ingin konsultasi / pemesanan Aplikasi SISKEDIK:\n\n` +
          `• Nama: ${name}\n` +
          `• Sekolah: ${school}\n` +
          `• Jenjang: ${level}\n` +
          `• Jumlah Siswa: ${students}\n` +
          (notes ? `• Catatan: ${notes}\n` : '') +
          `\nMohon informasi lisensi dan langkah implementasinya. Terima kasih.`;

        const waUrl = `https://api.whatsapp.com/send?phone=${CONFIG.WHATSAPP_NUMBER}&text=${encodeURIComponent(message)}`;
        window.open(waUrl, '_blank');
      });
    }

    // FAQ Accordion
    const faqToggles = document.querySelectorAll('.faq-toggle');
    faqToggles.forEach(toggle => {
      toggle.addEventListener('click', () => {
        const content = toggle.nextElementSibling;
        const icon = toggle.querySelector('.faq-icon');
        const isExpanded = !content.classList.contains('hidden');

        document.querySelectorAll('.faq-content').forEach(c => c.classList.add('hidden'));
        document.querySelectorAll('.faq-icon').forEach(i => i.classList.remove('rotate-180'));

        if (!isExpanded) {
          content.classList.remove('hidden');
          if (icon) icon.classList.add('rotate-180');
        }
      });
    });
  });
</script>
</body>
</html>
"""

body_html = generate_body(is_xml=False)
final_review_html = review_html_template.replace("__BODY_CONTENT__", body_html).replace("__WA_NUMBER__", WHATSAPP_NUMBER)

with open(base_dir / "review_halaman.html", "w", encoding="utf-8") as f:
    f.write(final_review_html)
with open(base_dir / "index.html", "w", encoding="utf-8") as f:
    f.write(final_review_html)
print("[OK] review_halaman.html and index.html written!")

# ------------------------------------------------------------------------------
# 2. Output siskedik_blogger_theme.xml
# ------------------------------------------------------------------------------
print("[*] Generating siskedik_blogger_theme.xml...")
blogger_xml_template = """<?xml version="1.0" encoding="UTF-8" ?>
<!DOCTYPE html>
<html b:version='2' class='v2' dir='ltr' xmlns='http://www.w3.org/1999/xhtml' xmlns:b='http://www.google.com/2005/gml/b' xmlns:data='http://www.google.com/2005/gml/data' xmlns:expr='http://www.google.com/2005/gml/expr'>
<head>
  <meta charset='UTF-8'/>
  <meta content='width=device-width, initial-scale=1.0, maximum-scale=5.0' name='viewport'/>
  <title><data:blog.pageTitle/></title>
  <meta content='SISKEDIK - Sistem Kehadiran Peserta Didik by WanDrone APP. Sistem presensi cerdas sekolah dengan pengenalan wajah AI offline, notifikasi WhatsApp real-time ke orang tua, rekapitulasi matriks 1-31 hari ber-Kop resmi Kemdikbud/Kemenag.' name='description'/>
  <meta content='siskedik, absensi wajah sekolah, aplikasi presensi siswa, wandrone app, absen whatsapp sekolah, rekap absensi kemdikbud' name='keywords'/>

  <!-- Open Graph -->
  <meta content='SISKEDIK — Sistem Kehadiran Peserta Didik' property='og:title'/>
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
    tailwind.config = {
      theme: {
        extend: {
          fontFamily: {
            heading: ['Outfit', 'sans-serif'],
            sans: ['Plus Jakarta Sans', 'sans-serif'],
            mono: ['JetBrains Mono', 'monospace'],
          },
          colors: {
            brand: {
              sky: '#0284c7',
              skyDark: '#0369a1',
              skyLight: '#e0f2fe',
              cyan: '#0891b2',
              wa: '#16a34a',
              waDark: '#15803d',
            }
          }
        }
      }
    };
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

__BODY_CONTENT__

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
  const CONFIG = {
    WHATSAPP_NUMBER: '__WA_NUMBER__',
    BRAND_NAME: 'SISKEDIK by WanDrone APP'
  };

  document.addEventListener('DOMContentLoaded', () => {
    // Mobile Drawer Navbar
    const menuToggle = document.getElementById('menu-toggle');
    const mobileMenu = document.getElementById('mobile-menu');
    const navLinks = document.querySelectorAll('.mobile-nav-link');
    const header = document.getElementById('main-header');

    if (menuToggle && mobileMenu) {
      menuToggle.addEventListener('click', () => {
        mobileMenu.classList.toggle('hidden');
      });

      navLinks.forEach(link => {
        link.addEventListener('click', () => {
          mobileMenu.classList.add('hidden');
        });
      });
    }

    window.addEventListener('scroll', () => {
      if (!header) return;
      if (window.scrollY > 20) {
        header.classList.add('shadow-md', 'bg-white/98');
      } else {
        header.classList.remove('shadow-md', 'bg-white/98');
      }
    });

    // Form Submission
    const form = document.getElementById('order-form');
    if (form) {
      form.addEventListener('submit', (e) => {
        e.preventDefault();
        const name = document.getElementById('order-name').value.trim();
        const school = document.getElementById('order-school').value.trim();
        const level = document.getElementById('order-level').value;
        const students = document.getElementById('order-students').value;
        const notes = document.getElementById('order-notes').value.trim();

        const message = `Halo WanDrone APP,\n` +
          `Saya ingin konsultasi / pemesanan Aplikasi SISKEDIK:\n\n` +
          `• Nama: ${name}\n` +
          `• Sekolah: ${school}\n` +
          `• Jenjang: ${level}\n` +
          `• Jumlah Siswa: ${students}\n` +
          (notes ? `• Catatan: ${notes}\n` : '') +
          `\nMohon informasi lisensi dan langkah implementasinya. Terima kasih.`;

        const waUrl = `https://api.whatsapp.com/send?phone=${CONFIG.WHATSAPP_NUMBER}&text=${encodeURIComponent(message)}`;
        window.open(waUrl, '_blank');
      });
    }

    // FAQ Accordion
    const faqToggles = document.querySelectorAll('.faq-toggle');
    faqToggles.forEach(toggle => {
      toggle.addEventListener('click', () => {
        const content = toggle.nextElementSibling;
        const icon = toggle.querySelector('.faq-icon');
        const isExpanded = !content.classList.contains('hidden');

        document.querySelectorAll('.faq-content').forEach(c => c.classList.add('hidden'));
        document.querySelectorAll('.faq-icon').forEach(i => i.classList.remove('rotate-180'));

        if (!isExpanded) {
          content.classList.remove('hidden');
          if (icon) icon.classList.add('rotate-180');
        }
      });
    });
  });
  //]]>
</script>
</body>
</html>
"""

body_xml = generate_body(is_xml=True)
final_blogger_xml = blogger_xml_template.replace("__BODY_CONTENT__", body_xml).replace("__WA_NUMBER__", WHATSAPP_NUMBER)

with open(base_dir / "siskedik_blogger_theme.xml", "w", encoding="utf-8") as f:
    f.write(final_blogger_xml)
print("[OK] siskedik_blogger_theme.xml generated successfully!")

# ------------------------------------------------------------------------------
# 3. Output Backup_Informasi_Web_SISKEDIK.docx (Professional & Concise)
# ------------------------------------------------------------------------------
print("[*] Generating Backup_Informasi_Web_SISKEDIK.docx...")

doc = docx.Document()
for section in doc.sections:
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

def add_title(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor(2, 132, 199)
    return p

def add_subtitle(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(16)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(100, 116, 139)
    return p

def add_heading_1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = RGBColor(15, 23, 42)
    return p

def add_heading_2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = RGBColor(3, 105, 161)
    return p

def add_paragraph(text, bold_prefix="", italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Arial"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(15, 23, 42)
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(10)
    r.font.italic = italic
    r.font.color.rgb = RGBColor(51, 65, 85)
    return p

def add_bullet(text, bold_prefix=""):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = "Arial"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(15, 23, 42)
    r = p.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(51, 65, 85)
    return p

def add_callout(text, title="INFORMASI:"):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Inches(6.5)
    cell = table.cell(0, 0)
    shd = parse_xml(r'<w:shd {} w:fill="F8FAFC"/>'.format(nsdecls('w')))
    cell._tc.get_or_add_tcPr().append(shd)
    borders = parse_xml(r'''
        <w:tcBorders {} >
            <w:top w:val="none"/>
            <w:left w:val="single" w:sz="20" w:space="0" w:color="0284C7"/>
            <w:bottom w:val="none"/>
            <w:right w:val="none"/>
        </w:tcBorders>
    '''.format(nsdecls('w')))
    cell._tc.get_or_add_tcPr().append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(5)
    r_t = p.add_run(f"[*] {title} ")
    r_t.font.bold = True
    r_t.font.color.rgb = RGBColor(3, 105, 161)
    r_c = p.add_run(text)
    r_c.font.size = Pt(9.5)
    r_c.font.color.rgb = RGBColor(30, 41, 59)
    doc.add_paragraph().paragraph_format.space_after = Pt(3)

add_title("DOKUMENTASI PRODUK SISKEDIK")
add_subtitle("Sistem Kehadiran Peserta Didik by WanDrone APP\nDokumentasi Informasi Halaman Web (https://siskedik.blogspot.com)")

# Section 1
add_heading_1("1. Gambaran Umum Produk")
add_paragraph(" adalah sistem presensi cerdas terintegrasi untuk instansi pendidikan (PAUD/TAUD, SD/MI, SMP/MTs, SMA/SMK/MA).", "SISKEDIK (Sistem Kehadiran Peserta Didik)")
add_paragraph("Sistem beroperasi pada server lokal komputer sekolah dan memancarkan portal web terpadu ke smartphone guru serta siswa melalui jaringan lokal tanpa instalasi aplikasi klien (Zero-Install Architecture).")

table = doc.add_table(rows=5, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = 'Table Grid'
items = [
    ("Nama Produk", "SISKEDIK — Sistem Kehadiran Peserta Didik"),
    ("Pengembang", "WanDrone APP"),
    ("Website Resmi", "https://siskedik.blogspot.com"),
    ("Kontak Pemesanan", "0851-7500-9498 (https://wa.me/6285175009498)"),
    ("Tautan Unduh", "https://drive.google.com/drive/u/2/folders/1RkvbZrZ2OLClUFHLDL6i8LXn4B_-1Sv7")
]
for i, (k, v) in enumerate(items):
    c0 = table.cell(i, 0)
    c1 = table.cell(i, 1)
    c0.width = Inches(2.0)
    c1.width = Inches(4.5)
    c0.paragraphs[0].text = k
    c0.paragraphs[0].runs[0].font.bold = True
    c0.paragraphs[0].runs[0].font.size = Pt(9.5)
    c1.paragraphs[0].text = v
    c1.paragraphs[0].runs[0].font.size = Pt(9.5)

doc.add_paragraph().paragraph_format.space_after = Pt(6)

# Section 2
add_heading_1("2. Fitur Utama Sistem")

add_heading_2("2.1. Presensi Wajah AI Offline")
add_bullet("Deteksi dan pengenalan wajah berkecepatan tinggi (< 1 detik) dengan embedding deep learning 128 dimensi.")
add_bullet("Beroperasi 100% offline tanpa ketergantungan koneksi internet.")
add_bullet("Mendukung kamera webcam internal, USB eksternal, atau kamera nirkabel (DroidCam/OBS).")
add_bullet("Umpan balik audio sapaan otomatis (.NET Native Speech) saat kehadiran terverifikasi.")

add_heading_2("2.2. WhatsApp Gateway Terpadu")
add_bullet("Pengiriman pesan otomatis ke nomor wali murid saat siswa hadir maupun pulang.")
add_bullet("Sistem antrean dinamis (3–7 detik per pesan) untuk menjaga keamanan nomor dari pemblokiran.")
add_bullet("Format pesan mendukung variabel nama, kelas, status, jam, tanggal, dan nama instansi.")
add_bullet("Fitur siaran pengumuman massal ke seluruh kontak atau per rombel.")

add_heading_2("2.3. Portal Jaringan & Poster Dual QR")
add_bullet("Akses langsung via peramban smartphone tanpa perlu unduh aplikasi tambahan.")
add_bullet("Deteksi otomatis status jaringan lokal komputer dan alamat IP server.")
add_bullet("Dukungan Hotspot Portable mandiri untuk kemandirian akses di lokasi tanpa router.")
add_bullet("Cetak poster panduan A4 dengan Dual QR Code (koneksi WiFi otomatis & link portal).")

add_heading_2("2.4. Portal Berbasis Peran (Multi-Role)")
add_bullet("Portal Kelas: Guru dan wali kelas dapat melakukan presensi dan rekapitulasi rombel.")
add_bullet("Portal Siswa: Pengecekan riwayat kehadiran mandiri menggunakan NISN dan tanggal lahir.")
add_bullet("Portal Guru: Akses administrasi dan profil tenaga pendidik.")

add_heading_2("2.5. Rekapitulasi 3-in-1 & Cetak Standar Dinas")
add_bullet("Rekap Harian: Rangkuman jam datang, pulang, dan status kehadiran lengkap.")
add_bullet("Rekap Bulanan Matriks: Tabel kalender 1–31 hari dengan indikator kehadiran dan persentase otomatis.")
add_bullet("Rekap Semester: Rangkuman evaluasi kehadiran satu semester penuh.")
add_bullet("Format Cetak Resmi: Dilengkapi kop surat resmi Kemdikbud/Kemenag dan kolom tanda tangan pimpinan lembaga.")

add_heading_2("2.6. Manajemen Data Master")
add_bullet("Profil Lembaga: Pengaturan identitas resmi, penomoran Kepala Sekolah (NIP/NIK), dan logo instansi.")
add_bullet("Dukungan Multi-Jenjang: PAUD/TAUD, SD/MI, SMP/MTs, dan SMA/SMK/MA.")
add_bullet("Impor & Ekspor Excel: Pemrosesan data siswa dan staf dalam jumlah besar secara efisien.")
add_bullet("Struktur Kelas: Penugasan wali kelas dan mutasi kenaikan rombel.")

add_heading_2("2.7. Keamanan & Kedaulatan Data")
add_bullet("Database SQLite WAL mode yang andal menangani konkurensi multi-perangkat.")
add_bullet("Struktur folder terisolasi yang terlindung dari risiko tertimpa saat pembaruan.")
add_bullet("Pencadangan data terpadu (arsip ZIP mandiri dan integrasi Google Drive).")
add_bullet("Lisensi resmi WanDrone APP terikat identitas perangkat keras (Hardware ID).")

add_callout(
    "Seluruh data kehadiran, foto wajah, dan basis data tersimpan pada perangkat server sekolah Anda tanpa transfer data ke server pihak ketiga.",
    "KEAMANAN DATA"
)

# Section 3
add_heading_1("3. Spesifikasi Teknis")
add_bullet("Sistem Operasi: Windows 10 / Windows 11 (64-bit).", "OS Server: ")
add_bullet("Minimal Intel Celeron / Core i3 / AMD Ryzen, RAM 4 GB, kapasitas disk 2 GB.", "Perangkat Server: ")
add_bullet("Webcam internal atau Webcam USB eksternal 720p / 1080p.", "Kamera: ")
add_bullet("Router WiFi lokal atau Hotspot internal komputer.", "Jaringan: ")
add_bullet("Peramban standar (Chrome, Edge, Safari) pada perangkat Android, iOS, atau PC.", "Klien Karyawan & Siswa: ")

# Section 4
add_heading_1("4. Kredensial Bawaan Sistem")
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

doc.add_paragraph().paragraph_format.space_after = Pt(8)

# Section 5
add_heading_1("5. Tanya Jawab (FAQ)")

add_paragraph("Q: Apakah presensi wajah membutuhkan akses internet?", bold_prefix="")
add_paragraph("A: Tidak. Sistem beroperasi 100% secara offline di komputer lokal.", italic=True)

add_paragraph("Q: Bagaimana siswa dan guru mengakses portal?", bold_prefix="")
add_paragraph("A: Melalui peramban web pada ponsel cerdas yang terhubung ke jaringan lokal server tanpa perlu instalasi aplikasi.", italic=True)

add_paragraph("Q: Apakah nomor WhatsApp pengirim aman?", bold_prefix="")
add_paragraph("A: Aman. Pengiriman pesan diatur dengan jeda dinamis 3-7 detik per pesan.", italic=True)

add_paragraph("Q: Bagaimana cara pemesanan dan aktivasi lisensi?", bold_prefix="")
add_paragraph("A: Hubungi WhatsApp WanDrone APP di nomor 0851-7500-9498 untuk aktivasi lisensi resmi dan pendampingan implementasi.", italic=True)

doc_path = base_dir / "Backup_Informasi_Web_SISKEDIK.docx"
doc.save(str(doc_path))
print(f"[OK] Backup_Informasi_Web_SISKEDIK.docx generated ({os.path.getsize(doc_path)} bytes)!")
