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
    "storyboard": "siskedik_storyboard.webp",
    "ghibli_1": "ghibli_panel_1.webp",
    "ghibli_2": "ghibli_panel_2.webp",
    "ghibli_3": "ghibli_panel_3.webp",
    "ghibli_4": "ghibli_panel_4.webp",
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

# Build Core Body HTML (Emotional, High-Converting & Illustrative)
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
      <nav class='hidden lg:flex items-center gap-7 font-medium text-sm text-slate-600'>
        <a class='hover:text-sky-600 transition-colors' href='#masalah'>Masalah</a>
        <a class='hover:text-sky-600 transition-colors' href='#fitur'>Fitur</a>
        <a class='hover:text-sky-600 transition-colors' href='#kisah'>Alur Kerja</a>
        <a class='hover:text-sky-600 transition-colors' href='#perbandingan'>Perbandingan</a>
        <a class='hover:text-sky-600 transition-colors' href='#manfaat'>Manfaat</a>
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
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#masalah'>Masalah</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#fitur'>Fitur</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#kisah'>Alur Kerja</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#perbandingan'>Perbandingan</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#manfaat'>Manfaat</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#unduh'>Unduh</a>
    <a class='mobile-nav-link block py-2.5 px-3 rounded-lg font-semibold text-slate-800 hover:bg-sky-50 hover:text-sky-600' href='#faq'>FAQ</a>
    <div class='pt-2 space-y-2'>
      <a class='w-full py-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-800 font-semibold text-sm text-center flex items-center justify-center gap-2 border border-slate-300' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-base'></i>
        <span>Unduh</span>
      </a>
      <a class='w-full py-3 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold text-sm text-center flex items-center justify-center gap-2 shadow-md shadow-emerald-600/20' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-lg'></i>
        <span>Hubungi Kami</span>
      </a>
    </div>
  </div>
</header>

<!-- HERO SECTION (THE BIG EMOTIONAL HOOK) -->
<section class='pt-28 sm:pt-36 pb-16 sm:pb-24 relative overflow-hidden bg-gradient-to-b from-sky-50/70 via-white to-slate-50'>
  <div class='absolute top-10 left-1/2 -translate-x-1/2 w-[700px] h-[350px] bg-sky-200/40 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  <div class='absolute top-48 right-10 w-[350px] h-[350px] bg-emerald-100/40 rounded-full blur-3xl -z-10 pointer-events-none'></div>
  
  <div class='max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 text-center'>
    
    <!-- Emotional Hook Badge -->
    <div class='inline-flex items-center gap-2 px-4 py-2 rounded-full bg-white/95 border border-sky-200 shadow-sm text-sky-900 text-xs sm:text-sm font-semibold mb-6'>
      <span class='w-2.5 h-2.5 rounded-full bg-emerald-500 animate-pulse'></span>
      <span>Bebaskan Guru dari Beban Absen Manual • Hadirkan Ketenangan untuk Orang Tua</span>
    </div>

    <!-- Main Emotional Headline -->
    <h1 class='font-heading text-3xl sm:text-5xl lg:text-6xl font-black text-slate-900 tracking-tight leading-[1.15] mb-6'>
      Waktu Mengajar Guru Terjaga, <br class='hidden sm:block'/>
      <span class='text-transparent bg-clip-text bg-gradient-to-r from-sky-600 via-cyan-600 to-emerald-600'>
        Hati Orang Tua Tenang Setiap Pagi
      </span>
    </h1>

    <!-- Sub-hook Narrative -->
    <p class='text-slate-600 text-base sm:text-lg leading-relaxed mb-8 max-w-3xl mx-auto'>
      Saat siswa melangkah masuk ke kelas, wajahnya terverifikasi dalam sekejap. Detik itu juga, notifikasi WhatsApp tiba di ponsel ayah dan ibu: <i>"Putra Anda telah tiba di kelas dengan selamat."</i> 
      Tanpa internet sekolah yang rewel. Tanpa biaya sewa bulanan. <b>100% mandiri di komputer sekolah Anda.</b>
    </p>

    <!-- Primary CTAs -->
    <div class='flex flex-col sm:flex-row items-center justify-center gap-4 mb-12'>
      <a class='w-full sm:w-auto px-8 py-4 rounded-2xl bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm sm:text-base shadow-xl shadow-emerald-600/30 hover:shadow-2xl hover:-translate-y-0.5 transition-all flex items-center justify-center gap-3 active:scale-95' href='{wa_order_url}' target='_blank'>
        <i class='fa-brands fa-whatsapp text-xl'></i>
        <span>Hubungi Kami</span>
      </a>
      <a class='w-full sm:w-auto px-8 py-4 rounded-2xl bg-white hover:bg-slate-50 text-slate-800 font-bold text-sm sm:text-base border border-slate-300 shadow-sm hover:shadow transition-all flex items-center justify-center gap-2.5 active:scale-95' href='{DOWNLOAD_URL}' target='_blank'>
        <i class='fa-brands fa-google-drive text-amber-500 text-xl'></i>
        <span>Unduh</span>
      </a>
    </div>

    <!-- 4 Key Value Pillars -->
    <div class='grid grid-cols-2 sm:grid-cols-4 gap-3 max-w-4xl mx-auto mb-14 text-left'>
      <div class='p-3.5 rounded-2xl bg-white/90 border border-slate-200/90 shadow-sm flex items-center gap-3'>
        <div class='w-9 h-9 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center shrink-0'>
          <i class='fa-brands fa-whatsapp text-lg'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>WhatsApp Otomatis</span>
          <span class='text-[10px] text-slate-500'>Kabar Instan ke Wali</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white/90 border border-slate-200/90 shadow-sm flex items-center gap-3'>
        <div class='w-9 h-9 rounded-xl bg-sky-100 text-sky-700 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-camera text-base'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Wajah AI &lt; 1 Detik</span>
          <span class='text-[10px] text-slate-500'>Sapaan Suara Personal</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white/90 border border-slate-200/90 shadow-sm flex items-center gap-3'>
        <div class='w-9 h-9 rounded-xl bg-cyan-100 text-cyan-700 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-plane-slash text-base'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>100% Offline Lokal</span>
          <span class='text-[10px] text-slate-500'>Bebas Gangguan Sinyal</span>
        </div>
      </div>
      <div class='p-3.5 rounded-2xl bg-white/90 border border-slate-200/90 shadow-sm flex items-center gap-3'>
        <div class='w-9 h-9 rounded-xl bg-amber-100 text-amber-700 flex items-center justify-center shrink-0'>
          <i class='fa-solid fa-hand-holding-dollar text-base'></i>
        </div>
        <div>
          <span class='font-heading font-bold text-xs text-slate-900 block'>Bebas Biaya Bulanan</span>
          <span class='text-[10px] text-slate-500'>Milik Sekolah Selamanya</span>
        </div>
      </div>
    </div>

    <!-- Centerpiece Software Showcase with Floating Illustrative Badges -->
    <div class='relative max-w-4xl mx-auto'>
      <div class='rounded-3xl p-3 bg-gradient-to-b from-sky-300/40 via-slate-200/30 to-slate-300/40 shadow-2xl border border-white/80'>
        <div class='rounded-2xl overflow-hidden bg-slate-900 border border-slate-700 shadow-inner group relative'>
          <img alt='Dashboard SISKEDIK Real Application' class='w-full h-auto object-cover group-hover:scale-[1.01] transition-transform duration-500' src='{get_img("dashboard", "02_dashboard_statistik.webp")}'/>
          <div class='absolute inset-0 bg-gradient-to-t from-slate-950/40 via-transparent to-transparent pointer-events-none'></div>
        </div>
      </div>

      <!-- Floating Badge 1: WA Notification on Top Right -->
      <div class='hidden sm:flex absolute -top-5 -right-5 bg-white/95 backdrop-blur-md border border-emerald-200 p-3.5 rounded-2xl shadow-xl items-center gap-3 max-w-xs text-left'>
        <div class='w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center text-lg shrink-0 shadow-md shadow-emerald-600/30'>
          <i class='fa-brands fa-whatsapp'></i>
        </div>
        <div>
          <span class='text-[11px] font-bold text-slate-900 block leading-tight'>Notifikasi Instan ke Wali</span>
          <span class='text-[10px] text-emerald-700 font-mono'>✓✓ Ahmad hadir di kelas 06:45</span>
        </div>
      </div>

      <!-- Floating Badge 2: AI Face Scan Bottom Left -->
      <div class='hidden sm:flex absolute -bottom-5 -left-5 bg-white/95 backdrop-blur-md border border-sky-200 p-3.5 rounded-2xl shadow-xl items-center gap-3 max-w-xs text-left'>
        <div class='w-10 h-10 rounded-xl bg-sky-600 text-white flex items-center justify-center text-lg shrink-0 shadow-md shadow-sky-600/30'>
          <i class='fa-solid fa-camera'></i>
        </div>
        <div>
          <span class='text-[11px] font-bold text-slate-900 block leading-tight'>Deteksi AI &lt; 1 Detik</span>
          <span class='text-[10px] text-sky-700 font-mono'>Audio: "Selamat pagi Ahmad!"</span>
        </div>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 2: KENYATAAN SEKOLAH HARI INI (EMOTIONAL PAIN POINTS) -->
<section class='py-16 sm:py-24 bg-white border-y border-slate-200' id='masalah'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-rose-100 text-rose-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-triangle-exclamation'></i>
        <span>Kenyataan Sekolah Setiap Pagi</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Tiga Beban yang Diam-Diam Menguras Waktu, Tenaga, dan Anggaran Sekolah
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Metode presensi lama sering kali menimbulkan ketidaknyamanan bagi guru, kecemasan bagi orang tua, dan beban tak terduga bagi keuangan sekolah.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-3 gap-8'>
      
      <!-- Card 1: Kecemasan Orang Tua -->
      <div class='light-card rounded-3xl p-6 sm:p-8 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-rose-300'>
        <div>
          <!-- Illustrative Graphic: Anxious Parent Phone -->
          <div class='h-40 rounded-2xl bg-gradient-to-tr from-rose-50 to-orange-50 border border-rose-100 flex flex-col items-center justify-center p-4 mb-6 relative overflow-hidden'>
            <div class='w-14 h-14 rounded-2xl bg-rose-500 text-white flex items-center justify-center text-2xl shadow-lg shadow-rose-500/30 mb-2'>
              <i class='fa-solid fa-heart-crack'></i>
            </div>
            <div class='text-xs font-mono text-rose-800 font-bold flex items-center gap-1.5'>
              <i class='fa-solid fa-clock'></i> 07:15 WIB — Tanpa Kabar
            </div>
            <div class='mt-1 text-[10px] text-slate-500 text-center'>
              "Apakah anak saya sudah sampai di kelas atau membolos?"
            </div>
          </div>

          <h3 class='font-heading font-bold text-lg text-slate-900 mb-2.5'>
            1. Kecemasan Orang Tua Tanpa Kepastian Kabar
          </h3>
          <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
            Setiap pagi orang tua melepas anak dengan rasa cemas. Ketiadaan kabar instan membuat ayah dan ibu bertanya-tanya sepanjang jam kerja apakah anak benar-benar telah sampai di kelas dengan aman.
          </p>
        </div>

        <div class='pt-4 mt-6 border-t border-slate-200/80 text-[11px] font-semibold text-rose-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-circle-exclamation'></i>
          <span>Menimbulkan kekhawatiran orang tua</span>
        </div>
      </div>

      <!-- Card 2: Waktu Mengajar Guru Tersita -->
      <div class='light-card rounded-3xl p-6 sm:p-8 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-amber-300'>
        <div>
          <!-- Illustrative Graphic: Paper Attendance Stack -->
          <div class='h-40 rounded-2xl bg-gradient-to-tr from-amber-50 to-yellow-50 border border-amber-100 flex flex-col items-center justify-center p-4 mb-6 relative overflow-hidden'>
            <div class='w-14 h-14 rounded-2xl bg-amber-500 text-white flex items-center justify-center text-2xl shadow-lg shadow-amber-500/30 mb-2'>
              <i class='fa-solid fa-hourglass-half'></i>
            </div>
            <div class='text-xs font-mono text-amber-900 font-bold flex items-center gap-1.5'>
              <i class='fa-solid fa-file-pen'></i> 15 Menit Tersita Tiap Pagi
            </div>
            <div class='mt-1 text-[10px] text-slate-500 text-center'>
              Memanggil 35 nama satu per satu + lembur rekap bulanan
            </div>
          </div>

          <h3 class='font-heading font-bold text-lg text-slate-900 mb-2.5'>
            2. Waktu Emas Belajar Mengajar Terbuang Sia-Sia
          </h3>
          <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
            15 menit pertama di kelas—waktu saat konsentrasi siswa paling prima—habis hanya untuk memanggil absen manual. Di akhir semester, guru dan staf TU harus lembur berhari-hari hanya untuk menghitung kehadiran rapor.
          </p>
        </div>

        <div class='pt-4 mt-6 border-t border-slate-200/80 text-[11px] font-semibold text-amber-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-clock-rotate-left'></i>
          <span>Menguras energi &amp; waktu mendidik</span>
        </div>
      </div>

      <!-- Card 3: Jeratan Biaya Bulanan & Alat Rusak -->
      <div class='light-card rounded-3xl p-6 sm:p-8 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-purple-300'>
        <div>
          <!-- Illustrative Graphic: Broken Fingerprint & Billing -->
          <div class='h-40 rounded-2xl bg-gradient-to-tr from-purple-50 to-indigo-50 border border-purple-100 flex flex-col items-center justify-center p-4 mb-6 relative overflow-hidden'>
            <div class='w-14 h-14 rounded-2xl bg-purple-600 text-white flex items-center justify-center text-2xl shadow-lg shadow-purple-600/30 mb-2'>
              <i class='fa-solid fa-receipt'></i>
            </div>
            <div class='text-xs font-mono text-purple-900 font-bold flex items-center gap-1.5'>
              <i class='fa-solid fa-ban'></i> Mesin Sidik Jari Sering Error
            </div>
            <div class='mt-1 text-[10px] text-slate-500 text-center'>
              + Tagihan sewa server awan jutaan rupiah per tahun
            </div>
          </div>

          <h3 class='font-heading font-bold text-lg text-slate-900 mb-2.5'>
            3. Jeratan Biaya Bulanan &amp; Fingerprint yang Macet
          </h3>
          <p class='text-xs sm:text-sm text-slate-600 leading-relaxed'>
            Mesin fingerprint lambat membaca saat tangan siswa berkeringat atau kotor, memicu antrean berdesakan. Sementara platform cloud terus menarik biaya langganan per kepala yang membebani kas sekolah.
          </p>
        </div>

        <div class='pt-4 mt-6 border-t border-slate-200/80 text-[11px] font-semibold text-purple-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-coins'></i>
          <span>Pemborosan anggaran kas sekolah</span>
        </div>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 3: FITUR UNGGULAN BERBASIS ILUSTRASI (FEATURE ILLUSTRATIONS) -->
<section class='py-16 sm:py-24 bg-slate-50 border-b border-slate-200' id='fitur'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-sky-100 text-sky-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-layer-group'></i>
        <span>Fitur Utama SISKEDIK</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Alur Kerja &amp; Kemudahan Fitur SISKEDIK
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Setiap fitur dirancang untuk mempermudah presensi harian sekolah dengan sistem yang praktis dan mandiri.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-8'>
      
      <!-- Illustration Card 1: Presensi Wajah AI & Audio Konfirmasi -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-sky-300'>
        <div>
          <!-- Illustrative Graphic: Camera Viewfinder with AI Face -->
          <div class='rounded-2xl bg-slate-900 p-4 mb-5 text-white relative overflow-hidden border border-slate-800'>
            <div class='flex items-center justify-between pb-2 border-b border-slate-800 text-[10px] text-slate-400 font-mono'>
              <span><i class='fa-solid fa-chalkboard-user text-emerald-400 mr-1'></i> Portal Kelas VIII-A</span>
              <span class='text-emerald-400 font-bold'>ONLINE OFFLINE</span>
            </div>
            
            <div class='py-4 flex flex-col items-center justify-center text-center'>
              <!-- Biometric Target Box -->
              <div class='w-20 h-20 rounded-2xl border-2 border-emerald-400 bg-slate-800/80 flex items-center justify-center relative mb-2 shadow-lg shadow-emerald-500/20'>
                <i class='fa-solid fa-user text-3xl text-slate-300'></i>
                <span class='absolute -bottom-2.5 bg-emerald-600 text-white text-[9px] font-mono font-bold px-2 py-0.5 rounded shadow'>
                  Presensi Cepat
                </span>
              </div>
              <div class='font-heading font-bold text-sm text-white mt-1'>Ahmad Fauzi</div>
              <div class='text-[10px] text-slate-400 font-mono'>NISN: 0084729184 • Hadir Tepat Waktu</div>
            </div>

            <div class='p-2 rounded-xl bg-sky-500/10 border border-sky-500/30 flex items-center gap-2 text-[10px] text-sky-300'>
              <i class='fa-solid fa-volume-high text-sky-400 shrink-0'></i>
              <span>Audio Speaker: <i>"Selamat pagi Ahmad Fauzi!"</i></span>
            </div>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            1. Presensi Wajah AI &amp; Sapaan Ramah
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Siswa cukup berdiri sejenak di depan webcam portal kelas. AI memverifikasi wajah &lt; 1 detik dan speaker memutar sapaan nama siswa secara personal yang membangkitkan rasa percaya diri anak.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-sky-700'>
          <span><i class='fa-solid fa-bolt mr-1'></i> Tanpa Sentuh (Higienis)</span>
          <span><i class='fa-solid fa-wifi-slash mr-1'></i> 100% Offline</span>
        </div>
      </div>

      <!-- Illustration Card 2: WhatsApp Gateway Otomatis -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-emerald-300'>
        <div>
          <!-- Illustrative Graphic: WhatsApp Message Bubble -->
          <div class='rounded-2xl bg-emerald-50/60 p-4 mb-5 border border-emerald-100 relative'>
            <div class='flex items-center gap-2 pb-2 mb-2 border-b border-emerald-200/60'>
              <div class='w-7 h-7 rounded-full bg-emerald-600 text-white flex items-center justify-center text-xs'>
                <i class='fa-brands fa-whatsapp'></i>
              </div>
              <div>
                <div class='text-xs font-bold text-slate-900 leading-tight'>SISKEDIK Info Sekolah</div>
                <div class='text-[10px] text-slate-500'>Online • Pengirim Resmi</div>
              </div>
            </div>

            <!-- Authentic Chat Bubble -->
            <div class='bg-white rounded-2xl rounded-tl-none p-3 text-[11px] text-slate-800 leading-relaxed shadow-sm border border-emerald-100'>
              <div class='font-bold text-emerald-800 mb-1 flex items-center gap-1 text-[10px] uppercase'>
                <i class='fa-solid fa-bell text-emerald-600'></i> Pemberitahuan Kehadiran
              </div>
              <p class='text-[11px] mb-1.5'>Yth. Wali Murid dari <b>Ahmad Fauzi</b>,</p>
              <div class='bg-emerald-50/80 rounded-lg p-2 font-mono text-[10px] space-y-0.5 mb-1.5 text-slate-700'>
                <div>• Waktu : <b>06:45:12 WIB</b></div>
                <div>• Kelas : <b>Kelas VIII-A</b></div>
                <div>• Status: <b class='text-emerald-700'>HADIR (TEPAT WAKTU)</b></div>
              </div>
              <div class='flex items-center justify-between text-[9px] text-slate-400 mt-1'>
                <span>SMP BINA INSANI MANDIRI</span>
                <span class='text-sky-600 font-bold'>06:45 <i class='fa-solid fa-check-double'></i></span>
              </div>
            </div>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            2. WhatsApp Instan ke Ponsel Orang Tua
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Menghapus rasa cemas orang tua di rumah. Begitu siswa terabsen di kelas, WhatsApp Gateway sekolah otomatis mengirimkan konfirmasi kehadiran dengan jeda antrean dinamis yang aman dari pemblokiran.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-emerald-700'>
          <span><i class='fa-solid fa-shield-heart mr-1'></i> Orang Tua Tenang</span>
          <span><i class='fa-solid fa-clock mr-1'></i> Jeda 3-7 Detik Aman</span>
        </div>
      </div>

      <!-- Illustration Card 3: Rekap Matriks 1-Klik Siap Cetak -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-indigo-300'>
        <div>
          <!-- Illustrative Graphic: Matrix Sheet & Kop Surat -->
          <div class='rounded-2xl bg-indigo-50/40 p-4 mb-5 border border-indigo-100 relative'>
            <div class='text-center pb-2 border-b border-indigo-200/60 mb-2'>
              <span class='text-[9px] font-mono uppercase tracking-wider text-slate-500 block font-bold'>KOP SURAT RESMI INSTANSI</span>
              <span class='text-xs font-heading font-bold text-slate-900'>REKAP KEHADIRAN KELAS VIII-A</span>
            </div>

            <!-- Mini Matrix Table -->
            <div class='bg-white rounded-xl border border-indigo-100 overflow-hidden text-[10px] font-mono shadow-sm'>
              <div class='bg-slate-100 px-2 py-1 flex justify-between font-bold text-slate-700 border-b border-slate-200'>
                <span>Nama Siswa</span>
                <span>Tgl 1 s.d 31</span>
                <span>Total</span>
              </div>
              <div class='px-2 py-1.5 flex justify-between items-center border-b border-slate-100 bg-emerald-50/30'>
                <span class='font-bold text-slate-900'>Ahmad Fauzi</span>
                <span class='text-emerald-700 font-bold'>[H] [H] [H]...</span>
                <span class='text-emerald-700 font-bold'>100%</span>
              </div>
              <div class='px-2 py-1.5 flex justify-between items-center text-slate-500'>
                <span>Anisa Rahma</span>
                <span class='text-emerald-700 font-bold'>[H] [H] [H]...</span>
                <span class='text-emerald-700 font-bold'>100%</span>
              </div>
            </div>

            <div class='mt-2 flex items-center justify-between text-[9px] text-slate-500'>
              <span>Pengesahan Kepala Sekolah: [OK]</span>
              <span class='text-indigo-600 font-bold'>Siap Cetak 1-Klik</span>
            </div>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            3. Rekap Matriks 1-Klik Siap Cetak
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Tinggalkan kebiasaan lembur berhari-hari. Rekapitulasi harian, matriks 1–31 hari bulanan, dan evaluasi semester langsung terbit rapi ber-kop surat resmi instansi serta kolom tanda tangan pimpinan.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-indigo-700'>
          <span><i class='fa-solid fa-print mr-1'></i> Bebas Lembur Rapor</span>
          <span><i class='fa-solid fa-file-signature mr-1'></i> Ber-Kop Resmi</span>
        </div>
      </div>

      <!-- Illustration Card 4: Portal Mandiri & Dual QR -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-cyan-300'>
        <div>
          <!-- Illustrative Graphic: Dual QR Poster Illustration -->
          <div class='rounded-2xl bg-cyan-50/50 p-4 mb-5 border border-cyan-100 flex flex-col items-center justify-center text-center'>
            <div class='w-full grid grid-cols-2 gap-2 mb-2'>
              <div class='p-2.5 rounded-xl bg-white border border-cyan-200 shadow-sm flex flex-col items-center'>
                <div class='w-10 h-10 rounded-lg bg-slate-900 text-white flex items-center justify-center text-xl mb-1'>
                  <i class='fa-solid fa-qrcode'></i>
                </div>
                <span class='text-[9px] font-bold text-slate-900'>QR 1: WiFi</span>
                <span class='text-[8px] text-slate-500'>Sambung Otomatis</span>
              </div>
              <div class='p-2.5 rounded-xl bg-white border border-cyan-200 shadow-sm flex flex-col items-center'>
                <div class='w-10 h-10 rounded-lg bg-sky-600 text-white flex items-center justify-center text-xl mb-1'>
                  <i class='fa-solid fa-mobile-screen-button'></i>
                </div>
                <span class='text-[9px] font-bold text-slate-900'>QR 2: Portal</span>
                <span class='text-[8px] text-slate-500'>Buka via Peramban</span>
              </div>
            </div>
            <span class='text-[10px] font-mono text-cyan-800 font-bold'>Poster A4 Siap Cetak &amp; Tempel di Kelas</span>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            4. Tanpa Install Aplikasi di HP
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Guru dan siswa tidak perlu mengunduh aplikasi apa pun dari toko aplikasi. Cukup scan poster Dual QR untuk otomatis tersambung ke WiFi dan membuka portal kelas langsung di browser HP.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-cyan-700'>
          <span><i class='fa-solid fa-mobile-screen mr-1'></i> Hemat Memori HP</span>
          <span><i class='fa-solid fa-qrcode mr-1'></i> Dual QR Instan</span>
        </div>
      </div>

      <!-- Illustration Card 5: Impor Data Massal Excel -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-emerald-300'>
        <div>
          <!-- Illustrative Graphic: Excel Import Flow -->
          <div class='rounded-2xl bg-emerald-50/50 p-4 mb-5 border border-emerald-100'>
            <div class='flex items-center justify-between p-2 rounded-xl bg-white border border-emerald-200 shadow-sm mb-2'>
              <div class='flex items-center gap-2'>
                <i class='fa-solid fa-file-excel text-emerald-600 text-xl'></i>
                <div>
                  <div class='text-[10px] font-bold text-slate-900'>Template_Siswa.xlsx</div>
                  <div class='text-[9px] text-slate-500 font-mono'>NISN • Nama • Kelas • WA Wali</div>
                </div>
              </div>
              <span class='text-[9px] font-bold bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded'>1-Klik</span>
            </div>

            <div class='py-2 px-3 rounded-xl bg-slate-900 text-white text-[10px] font-mono flex items-center justify-between'>
              <span><i class='fa-solid fa-database text-sky-400 mr-1.5'></i> Database SQLite</span>
              <span class='text-emerald-400 font-bold'>Selesai &lt; 5 Detik</span>
            </div>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            5. Impor Data Cepat via Excel Standar
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Khawatir repot memasukkan ratusan siswa? Cukup salin dari buku induk sekolah ke format Excel kami, unggah satu kali, dan seluruh data siswa, kelas, serta nomor kontak orang tua langsung terdaftar.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-emerald-700'>
          <span><i class='fa-solid fa-file-excel mr-1'></i> Format Standar .xlsx</span>
          <span><i class='fa-solid fa-keyboard mr-1'></i> Tanpa Ketik Ulang</span>
        </div>
      </div>

      <!-- Illustration Card 6: 100% Offline & Kedaulatan Data -->
      <div class='light-card rounded-3xl p-6 sm:p-7 bg-white border border-slate-200 flex flex-col justify-between group hover:border-purple-300'>
        <div>
          <!-- Illustrative Graphic: Local Storage Shield -->
          <div class='rounded-2xl bg-purple-50/50 p-4 mb-5 border border-purple-100 text-center flex flex-col items-center justify-center'>
            <div class='w-12 h-12 rounded-2xl bg-purple-600 text-white flex items-center justify-center text-xl shadow-lg shadow-purple-600/30 mb-2'>
              <i class='fa-solid fa-shield-halved'></i>
            </div>
            <div class='text-xs font-bold text-slate-900'>100% Server Mandiri di Sekolah</div>
            <div class='text-[10px] text-slate-500 font-mono mt-0.5'>Bebas Kebocoran Server Awan • Backup ZIP Mandiri</div>
          </div>

          <h3 class='font-heading font-bold text-base sm:text-lg text-slate-900 mb-2'>
            6. Kedaulatan Data &amp; Bebas Kuota
          </h3>
          <p class='text-xs text-slate-600 leading-relaxed mb-3'>
            Seluruh foto wajah, catatan kehadiran, dan data pribadi siswa tersimpan secara aman di dalam komputer sekolah Anda sendiri. Tidak ada data yang diunggah ke pihak ketiga dan tidak terganggu saat internet mati.
          </p>
        </div>

        <div class='pt-3 border-t border-slate-100 flex items-center justify-between text-[11px] font-semibold text-purple-700'>
          <span><i class='fa-solid fa-lock mr-1'></i> Enkripsi Database Lokal</span>
          <span><i class='fa-solid fa-cloud-slash mr-1'></i> Bebas Sewa Awan</span>
        </div>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 4: KISAH PAGI DI SEKOLAH (EMOTIONAL WORKFLOW STORYTELLING) -->
<section class='py-16 sm:py-24 bg-white border-b border-slate-200' id='kisah'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-clock'></i>
        <span>Alur Pagi di Sekolah</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Dari Kehadiran Siswa di Kelas Hingga Notifikasi ke Orang Tua
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Alur terpadu yang menghubungkan kehadiran di kelas dengan informasi orang tua secara tertib dan efisien.
      </p>
    </div>

    <!-- Storyboard Illustration Visual Card -->
    <div class='mb-14 max-w-4xl mx-auto'>
      <div class='rounded-3xl p-2.5 sm:p-3 bg-white border border-slate-200 shadow-xl overflow-hidden group hover:border-sky-300 transition-all'>
        <img alt='Storyboard Alur Harian Aplikasi SISKEDIK' class='w-full h-auto rounded-2xl shadow-sm' src='{get_img("storyboard", "siskedik_storyboard.webp")}'/>
      </div>
    </div>

    <!-- 4-Step Ghibli Illustrated Storyboard Grid -->
    <div class='grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6'>
      
      <!-- Step 1: Presensi HP di Tripod -->
      <div class='light-card rounded-3xl p-4 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-sky-300 hover:shadow-lg transition-all'>
        <div>
          <div class='rounded-2xl overflow-hidden mb-4 border border-slate-200 relative group-hover:scale-[1.02] transition-transform duration-300 bg-slate-100'>
            <img alt='Sesi Scan Wajah via HP Tripod' class='w-full h-44 object-cover' src='{get_img("ghibli_1", "ghibli_panel_1.webp")}'/>
            <span class='absolute top-3 left-3 w-7 h-7 rounded-xl bg-sky-600 text-white font-bold text-xs flex items-center justify-center shadow-md'>
              1
            </span>
            <span class='absolute bottom-2.5 right-2.5 bg-slate-900/80 backdrop-blur-sm text-emerald-400 text-[10px] font-mono font-bold px-2 py-0.5 rounded-lg'>
              06:45 WIB
            </span>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-1.5'>
            1. Presensi via HP Tripod
          </h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Guru memasang smartphone di atas tripod meja kelas. Siswa berdiri sejenak di depan kamera; wajah terverifikasi cepat dan higienis tanpa sentuhan.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200 text-[11px] font-semibold text-sky-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-camera'></i> Wajah Terpindai Cepat
        </div>
      </div>

      <!-- Step 2: Absen Tercatat Otomatis & Notifikasi Suara -->
      <div class='light-card rounded-3xl p-4 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-emerald-300 hover:shadow-lg transition-all'>
        <div>
          <div class='rounded-2xl overflow-hidden mb-4 border border-slate-200 relative group-hover:scale-[1.02] transition-transform duration-300 bg-slate-100'>
            <img alt='Absen Tercatat Otomatis dan Notifikasi Suara' class='w-full h-44 object-cover' src='{get_img("ghibli_2", "ghibli_panel_2.webp")}'/>
            <span class='absolute top-3 left-3 w-7 h-7 rounded-xl bg-emerald-600 text-white font-bold text-xs flex items-center justify-center shadow-md'>
              2
            </span>
            <span class='absolute bottom-2.5 right-2.5 bg-slate-900/80 backdrop-blur-sm text-sky-300 text-[10px] font-mono font-bold px-2 py-0.5 rounded-lg'>
              +1 Detik
            </span>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-1.5'>
            2. Tercatat Otomatis di Aplikasi
          </h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Absen langsung <b>tercatat otomatis di aplikasi sekolah</b> secara real-time. Speaker memutar sapaan audio konfirmasi: <i>"Absensi Berhasil!"</i>.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200 text-[11px] font-semibold text-emerald-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-database'></i> Database Otomatis Update
        </div>
      </div>

      <!-- Step 3: Notifikasi WhatsApp ke Orang Tua -->
      <div class='light-card rounded-3xl p-4 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-teal-300 hover:shadow-lg transition-all'>
        <div>
          <div class='rounded-2xl overflow-hidden mb-4 border border-slate-200 relative group-hover:scale-[1.02] transition-transform duration-300 bg-slate-100'>
            <img alt='Notifikasi WhatsApp Orang Tua' class='w-full h-44 object-cover' src='{get_img("ghibli_3", "ghibli_panel_3.webp")}'/>
            <span class='absolute top-3 left-3 w-7 h-7 rounded-xl bg-teal-600 text-white font-bold text-xs flex items-center justify-center shadow-md'>
              3
            </span>
            <span class='absolute bottom-2.5 right-2.5 bg-slate-900/80 backdrop-blur-sm text-emerald-400 text-[10px] font-mono font-bold px-2 py-0.5 rounded-lg'>
              +3 Detik
            </span>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-1.5'>
            3. Kabar WhatsApp ke Orang Tua
          </h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Ponsel orang tua di rumah bergetar menerima notifikasi WhatsApp resmi: <i>"Anak Anda telah hadir di kelas pukul 06.45."</i> Hati orang tua tenang.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200 text-[11px] font-semibold text-teal-700 flex items-center gap-1.5'>
          <i class='fa-brands fa-whatsapp'></i> Orang Tua Tenang di Rumah
        </div>
      </div>

      <!-- Step 4: Rekap Otomatis & Guru Nyaman Mengajar -->
      <div class='light-card rounded-3xl p-4 bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-purple-300 hover:shadow-lg transition-all'>
        <div>
          <div class='rounded-2xl overflow-hidden mb-4 border border-slate-200 relative group-hover:scale-[1.02] transition-transform duration-300 bg-slate-100'>
            <img alt='Rekap Absensi Otomatis oleh Guru' class='w-full h-44 object-cover' src='{get_img("ghibli_4", "ghibli_panel_4.webp")}'/>
            <span class='absolute top-3 left-3 w-7 h-7 rounded-xl bg-purple-600 text-white font-bold text-xs flex items-center justify-center shadow-md'>
              4
            </span>
            <span class='absolute bottom-2.5 right-2.5 bg-slate-900/80 backdrop-blur-sm text-purple-300 text-[10px] font-mono font-bold px-2 py-0.5 rounded-lg'>
              07:00 WIB
            </span>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-1.5'>
            4. Guru Mengajar &amp; Rekap Beres
          </h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Guru melihat seluruh rombel hadir lengkap via tablet/HP tanpa absen kertas, langsung fokus mengajar. Matriks rekapitulasi bulanan siap dicetak ber-kop resmi.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200 text-[11px] font-semibold text-purple-700 flex items-center gap-1.5'>
          <i class='fa-solid fa-print'></i> Bebas Lembur Rekap Rapor
        </div>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 5: PERBANDINGAN SEBELUM VS SESUDAH SISKEDIK -->
<section class='py-16 sm:py-24 bg-slate-50 border-b border-slate-200' id='perbandingan'>
  <div class='max-w-6xl mx-auto px-4 sm:px-6 lg:px-8'>
    
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-slate-200 text-slate-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-code-compare'></i>
        <span>Perbandingan Nyata</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Sebelum vs Sesudah Menggunakan SISKEDIK
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        Perbedaan mendasar yang langsung dirasakan oleh seluruh warga sekolah sejak hari pertama implementasi.
      </p>
    </div>

    <div class='grid grid-cols-1 md:grid-cols-2 gap-8'>
      
      <!-- Era Lama -->
      <div class='rounded-3xl p-6 sm:p-8 bg-rose-50/50 border border-rose-200/80 shadow-sm'>
        <div class='flex items-center gap-3 mb-6'>
          <div class='w-10 h-10 rounded-xl bg-rose-500 text-white flex items-center justify-center text-lg'>
            <i class='fa-solid fa-xmark'></i>
          </div>
          <div>
            <h3 class='font-heading font-bold text-lg text-rose-950'>Metode Presensi Konvensional</h3>
            <span class='text-xs text-rose-700 font-mono'>Fingerprint Lama &amp; Buku Kertas</span>
          </div>
        </div>

        <ul class='space-y-4 text-xs sm:text-sm text-slate-700'>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-xmark text-rose-500 mt-1 shrink-0'></i>
            <span><b>Antrean Berdesakan:</b> Mesin sidik jari sering gagal membaca jari basah/kotor, memicu antrean dan keterlambatan.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-xmark text-rose-500 mt-1 shrink-0'></i>
            <span><b>Jam Mengajar Terpotong:</b> Guru menghabiskan 15 menit awal pelajaran untuk memanggil nama murid satu per satu.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-xmark text-rose-500 mt-1 shrink-0'></i>
            <span><b>Orang Tua Khawatir:</b> Tidak ada kepastian apakah anak benar-benar sudah tiba di sekolah atau membolos.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-xmark text-rose-500 mt-1 shrink-0'></i>
            <span><b>Lembur Rekap Rapor:</b> Staf dan wali kelas harus menghitung manual ratusan kehadiran di akhir semester.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-xmark text-rose-500 mt-1 shrink-0'></i>
            <span><b>Beban Tagihan Bulanan:</b> Biaya sewa aplikasi awan per siswa yang terus menguras anggaran operasional sekolah.</span>
          </li>
        </ul>
      </div>

      <!-- Bersama SISKEDIK -->
      <div class='rounded-3xl p-6 sm:p-8 bg-emerald-50/50 border border-emerald-200/80 shadow-sm'>
        <div class='flex items-center gap-3 mb-6'>
          <div class='w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center text-lg shadow-md shadow-emerald-600/30'>
            <i class='fa-solid fa-check'></i>
          </div>
          <div>
            <h3 class='font-heading font-bold text-lg text-emerald-950'>Bersama SISKEDIK</h3>
            <span class='text-xs text-emerald-700 font-mono'>AI Mandiri &amp; Otomasi Penuh</span>
          </div>
        </div>

        <ul class='space-y-4 text-xs sm:text-sm text-slate-700'>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-check text-emerald-600 mt-1 shrink-0'></i>
            <span><b>Presensi Kilat &lt; 1 Detik:</b> Cukup tatap kamera di kelas tanpa sentuh alat apa pun, cepat dan higienis.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-check text-emerald-600 mt-1 shrink-0'></i>
            <span><b>Guru Fokus Mendidik:</b> Kehadiran otomatis terdata di layar HP guru; pelajaran langsung dimulai tepat waktu.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-check text-emerald-600 mt-1 shrink-0'></i>
            <span><b>Ketenangan Orang Tua:</b> Notifikasi WhatsApp resmi langsung bergetar di ponsel ayah dan ibu secara otomatis.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-check text-emerald-600 mt-1 shrink-0'></i>
            <span><b>Rekap 1-Klik Siap Cetak:</b> Matriks kalender 1–31 hari dan rapor semester otomatis terbit ber-kop resmi lembaga.</span>
          </li>
          <li class='flex items-start gap-3'>
            <i class='fa-solid fa-circle-check text-emerald-600 mt-1 shrink-0'></i>
            <span><b>Sekali Beli Milik Selamanya:</b> Tanpa biaya bulanan per siswa dan tanpa ketergantungan sewa server awan.</span>
          </li>
        </ul>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 6: MANFAAT UNTUK 4 PILAR SEKOLAH (WHO BENEFITS) -->
<section class='py-16 sm:py-24 bg-white border-b border-slate-200' id='manfaat'>
  <div class='max-w-7xl mx-auto px-4 sm:px-6 lg:px-8'>
    
    <div class='text-center max-w-3xl mx-auto mb-16'>
      <div class='inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full bg-teal-100 text-teal-800 text-xs font-mono uppercase tracking-wider mb-3'>
        <i class='fa-solid fa-hand-holding-heart'></i>
        <span>Dampak Nyata</span>
      </div>
      <h2 class='font-heading text-2xl sm:text-4xl font-extrabold text-slate-900 tracking-tight mb-4'>
        Kemudahan untuk Setiap Pihak di Sekolah
      </h2>
      <p class='text-slate-600 text-sm sm:text-base leading-relaxed'>
        SISKEDIK membantu menyelaraskan kebutuhan pihak sekolah, guru, orang tua, dan murid secara praktis.
      </p>
    </div>

    <div class='grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6'>
      
      <!-- Kepala Sekolah -->
      <div class='light-card p-6 rounded-3xl bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-sky-300'>
        <div>
          <div class='w-12 h-12 rounded-2xl bg-sky-100 text-sky-700 flex items-center justify-center text-xl mb-4'>
            <i class='fa-solid fa-user-tie'></i>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-2'>Kepala Sekolah &amp; Yayasan</h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Kedisiplinan terpantau transparan dan akurat tanpa beban biaya langganan bulanan.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200/80 text-[11px] font-semibold text-sky-700'>
          Transparan &amp; Efisien
        </div>
      </div>

      <!-- Guru & Wali Kelas -->
      <div class='light-card p-6 rounded-3xl bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-emerald-300'>
        <div>
          <div class='w-12 h-12 rounded-2xl bg-emerald-100 text-emerald-700 flex items-center justify-center text-xl mb-4'>
            <i class='fa-solid fa-chalkboard-user'></i>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-2'>Guru &amp; Wali Kelas</h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Bebas dari beban memanggil absen dan mencatat kertas setiap hari. Cukup pantau status rombel via smartphone dan fokus pada proses mengajar.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200/80 text-[11px] font-semibold text-emerald-700'>
          Administrasi Lebih Ringan
        </div>
      </div>

      <!-- Orang Tua Murid -->
      <div class='light-card p-6 rounded-3xl bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-teal-300'>
        <div>
          <div class='w-12 h-12 rounded-2xl bg-teal-100 text-teal-700 flex items-center justify-center text-xl mb-4'>
            <i class='fa-solid fa-people-roof'></i>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-2'>Orang Tua / Wali Murid</h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Merasa tenang karena mendapat konfirmasi WhatsApp otomatis saat putra-putrinya telah hadir di kelas.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200/80 text-[11px] font-semibold text-teal-700'>
          Ketenangan Orang Tua
        </div>
      </div>

      <!-- Peserta Didik -->
      <div class='light-card p-6 rounded-3xl bg-slate-50 border border-slate-200 flex flex-col justify-between group hover:border-purple-300'>
        <div>
          <div class='w-12 h-12 rounded-2xl bg-purple-100 text-purple-700 flex items-center justify-center text-xl mb-4'>
            <i class='fa-solid fa-graduation-cap'></i>
          </div>
          <h4 class='font-heading font-bold text-base text-slate-900 mb-2'>Peserta Didik</h4>
          <p class='text-xs text-slate-600 leading-relaxed'>
            Pengalaman presensi yang tertib dan praktis dengan sapaan audio nama sendiri, serta portal mandiri cek kehadiran via NISN.
          </p>
        </div>
        <div class='pt-3 mt-4 border-t border-slate-200/80 text-[11px] font-semibold text-purple-700'>
          Praktis &amp; Ramah Siswa
        </div>
      </div>

    </div>

  </div>
</section>

<!-- SECTION 7: DUKUNGAN JENJANG SEKOLAH -->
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

<!-- SECTION 8: DOWNLOAD SECTION -->
<section class='py-16 sm:py-20 bg-gradient-to-b from-white via-sky-50/40 to-white' id='unduh'>
  <div class='max-w-4xl mx-auto px-4 sm:px-6 lg:px-8'>
    <div class='light-card rounded-3xl p-6 sm:p-10 bg-white border border-slate-200 shadow-lg'>
      <div class='text-center max-w-xl mx-auto mb-8'>
        <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
          <i class='fa-brands fa-google-drive'></i>
          <span>Unduh</span>
        </div>
        <h2 class='font-heading text-2xl sm:text-3xl font-black text-slate-900 tracking-tight mb-2.5'>
          Unduh SISKEDIK
        </h2>
        <p class='text-slate-600 text-xs sm:text-sm leading-relaxed'>
          Paket instalasi resmi untuk sistem operasi Windows (64-bit).
        </p>
      </div>

      <div class='bg-slate-50 border border-slate-200 rounded-2xl p-5 sm:p-7 mb-6'>
        <div class='flex flex-col sm:flex-row items-center justify-between gap-5'>
          <div class='flex items-center gap-4 text-center sm:text-left'>
            <div class='w-12 h-12 rounded-xl bg-amber-100 text-amber-600 flex items-center justify-center text-2xl shrink-0'>
              <i class='fa-brands fa-google-drive'></i>
            </div>
            <div>
              <h4 class='font-heading font-bold text-sm sm:text-base text-slate-900'>Paket Lengkap SISKEDIK</h4>
              <p class='text-[11px] text-slate-500 font-mono'>Platform: Windows 10 / 11 (64-bit)</p>
              <div class='flex flex-wrap items-center justify-center sm:justify-start gap-3 mt-1.5 text-xs text-slate-600'>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Bebas Biaya Bulanan</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Server Lokal Mandiri</span>
                <span class='inline-flex items-center gap-1'><i class='fa-solid fa-check text-emerald-500'></i> Lisensi Komputer Sekolah</span>
              </div>
            </div>
          </div>
          <a class='w-full sm:w-auto px-6 py-3 rounded-xl bg-sky-600 hover:bg-sky-700 text-white font-semibold text-xs sm:text-sm shadow-md shadow-sky-600/20 hover:shadow transition-all flex items-center justify-center gap-2 active:scale-95 shrink-0' href='{DOWNLOAD_URL}' target='_blank'>
            <i class='fa-solid fa-download'></i>
            <span>Unduh</span>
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

<!-- SECTION 9: FORM PEMESANAN WHATSAPP & FAQ -->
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
        Lengkapi formulir berikut untuk informasi lisensi resmi dan pendampingan implementasi di sekolah Anda.
      </p>
    </div>

    <!-- Interactive Form -->
    <div class='light-card rounded-2xl p-6 sm:p-8 bg-slate-50 border border-slate-200 shadow-md mb-16' id='form-konsultasi-section'>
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
          <span>Kirim Pesan</span>
        </button>
      </form>
    </div>

    <!-- FAQ SECTION -->
    <div id='faq'>
      <div class='text-center max-w-xl mx-auto mb-8'>
        <div class='inline-flex items-center gap-2 px-3 py-1 rounded-full bg-slate-200 text-slate-800 text-xs font-mono uppercase tracking-wider mb-2.5'>
          <i class='fa-solid fa-circle-question'></i>
          <span>Tanya Jawab</span>
        </div>
        <h3 class='font-heading text-xl sm:text-2xl font-bold text-slate-900'>
          Pertanyaan Umum (FAQ)
        </h3>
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
            <span>Bagaimana jika sekolah belum memiliki router WiFi?</span>
            <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
          </button>
          <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
            Komputer server dapat mengaktifkan fitur Hotspot Portable bawaan langsung dari aplikasi untuk menyediakan akses nirkabel mandiri bagi perangkat di sekitar.
          </div>
        </div>

        <div class='light-card rounded-xl bg-white border border-slate-200 overflow-hidden'>
          <button class='faq-toggle w-full px-5 py-3.5 text-left flex items-center justify-between font-heading font-bold text-slate-900 text-sm focus:outline-none'>
            <span>Apakah pengiriman notifikasi WhatsApp massal aman dari pemblokiran?</span>
            <i class='fa-solid fa-chevron-down faq-icon text-slate-400 text-xs transition-transform duration-300'></i>
          </button>
          <div class='faq-content hidden px-5 pb-4 text-xs text-slate-600 leading-relaxed border-t border-slate-100 pt-2.5'>
            Aman. Antrean pesan diproses secara dinamis dengan interval 3 hingga 7 detik per pengiriman untuk menjaga reputasi dan keamanan akun WhatsApp sekolah.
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
          Sistem presensi cerdas peserta didik berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berformat resmi siap cetak.
        </p>
        <p class='text-[11px] text-slate-500 font-mono'>
          📍 WanDrone APP • Palembang, Indonesia
        </p>
      </div>

      <div>
        <h4 class='font-heading font-bold text-xs text-white mb-3.5 uppercase tracking-wider'>Navigasi</h4>
        <ul class='space-y-2 text-xs text-slate-400'>
          <li><a class='hover:text-sky-400 transition-colors' href='#masalah'>Masalah</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#fitur'>Fitur</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#kisah'>Alur Kerja</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#perbandingan'>Perbandingan</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='#manfaat'>Manfaat</a></li>
          <li><a class='hover:text-sky-400 transition-colors' href='{DOWNLOAD_URL}' target='_blank'>Unduh</a></li>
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
        &#169; 2026 <b>SISKEDIK by WanDrone APP</b>.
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
  <meta name="description" content="Sistem presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berformat resmi siap cetak.">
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

<!-- JavaScript Logic -->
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
  <meta content='Sistem presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berformat resmi siap cetak.' name='description'/>
  <meta content='summary_large_image' name='twitter:card'/>
  <meta content='SISKEDIK — Sistem Kehadiran Peserta Didik' property='og:title'/>
  <meta content='Sistem presensi cerdas sekolah berbasis pengenalan wajah AI offline, notifikasi instan orang tua via WhatsApp, dan rekapitulasi otomatis berformat resmi siap cetak.' property='og:description'/>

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
# 3. Output Backup_Informasi_Web_SISKEDIK.docx (Emotional, Structured & Comprehensive)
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

# Section 1: Nilai & Visi
add_heading_1("1. Gambaran Umum & Nilai Emosional Produk")
add_paragraph(" adalah sistem presensi cerdas mandiri yang dibangun untuk mengatasi kecemasan orang tua dan membebaskan guru dari rutinitas administratif manual.", "SISKEDIK (Sistem Kehadiran Peserta Didik)")
add_paragraph("Fokus utama SISKEDIK adalah memberikan kepastian waktu tiba anak secara instan ke ponsel orang tua via WhatsApp, menghadirkan presensi wajah kilat berbalut sapaan suara ramah di ruang kelas, dan menghasilkan rekapitulasi matriks 1–31 hari berformat resmi tanpa ketergantungan koneksi internet.")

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

# Section 2: Beban Sekolah
add_heading_1("2. Tiga Beban Nyata Sekolah Hari Ini (Pain Points)")
add_paragraph("Metode presensi lama terbukti menguras energi warga sekolah:")
add_bullet("Kecemasan Orang Tua Tanpa Kabar: Orang tua melepas anak berangkat dari rumah dengan rasa was-was. Ketiadaan kabar membuat ayah dan ibu cemas sepanjang hari apakah anak sampai di kelas atau membolos.")
add_bullet("Waktu Mengajar Guru Tersita: 15 menit pertama di kelas habis hanya untuk memanggil 35 siswa satu per satu. Di akhir semester, guru dan staf TU harus lembur berhari-hari menghitung rekap kehadiran untuk buku rapor.")
add_bullet("Jeratan Biaya Bulanan & Alat Macet: Mesin fingerprint sering error membaca jari yang kotor atau basah sehingga memicu antrean. Sementara platform cloud terus menarik biaya sewa bulanan per siswa yang membebani kas sekolah.")

# Section 3: Fitur Utama
add_heading_1("3. Solusi & Fitur Unggulan Sistem")

add_heading_2("3.1. Presensi Wajah AI & Sapaan Audio")
add_bullet("Deteksi biometrik wajah langsung melalui webcam portal kelas secara 100% offline.")
add_bullet("Umpan balik audio bersuara menyebutkan nama siswa saat kehadiran tercatat.")
add_bullet("Operasional langsung di ruang kelas melalui Portal Kelas tanpa sentuhan fisik (higienis).")

add_heading_2("3.2. WhatsApp Gateway Terpadu & Antrean Aman")
add_bullet("Pengiriman pesan otomatis ke nomor ponsel wali murid saat siswa hadir maupun pulang.")
add_bullet("Algoritma antrean dinamis (3–7 detik per pesan) untuk menjaga keamanan nomor dari risiko blokir.")
add_bullet("Format pesan memuat rincian nama siswa, jam tiba, status kedisiplinan, dan identitas sekolah.")

add_heading_2("3.3. Rekapitulasi Matriks 1–31 Hari & Cetak Resmi")
add_bullet("Rekap harian, matriks kalender 1–31 hari bulanan, dan evaluasi semester siap dicetak dalam 1-klik.")
add_bullet("Format cetak dilengkapi kop surat resmi instansi dan kolom pengesahan pimpinan sekolah.")

add_heading_2("3.4. Portal Mandiri Tanpa Install (Poster Dual QR)")
add_bullet("Akses langsung via browser smartphone tanpa perlu mengunduh aplikasi tambahan yang memakan memori HP.")
add_bullet("Cetak poster panduan A4 dengan Dual QR Code: satu QR untuk auto-connect WiFi dan satu QR untuk membuka portal.")

add_heading_2("3.5. Impor Massal Data Siswa via Excel")
add_bullet("Dukungan penuh lembar kerja Excel standar (.xlsx) untuk pendaftaran ratusan siswa dan guru sekaligus.")
add_bullet("Proses impor selesai dalam hitungan detik tanpa perlu pengetikan manual satu per satu.")

add_heading_2("3.6. Server Mandiri 100% Offline & Kedaulatan Data")
add_bullet("Database SQLite lokal berkecepatan tinggi tanpa transmisi data ke server pihak ketiga.")
add_bullet("Pencadangan arsip ZIP mandiri dan sistem lisensi resmi terikat perangkat keras (Hardware ID).")

# Section 4: Alur Pagi
add_heading_1("4. Alur Pagi di Sekolah (Workflow)")
add_paragraph("Alur harian SISKEDIK beroperasi secara terpadu:")

storyboard_path = opt_dir / "siskedik_storyboard.jpg"
if storyboard_path.exists():
    doc.add_picture(str(storyboard_path), width=Inches(6.2))
    p_img = doc.paragraphs[-1]
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

add_bullet("Langkah 1 (06:45 WIB - Presensi via HP Tripod): Guru menyiapkan smartphone di atas tripod meja kelas. Siswa berdiri sejenak di depan kamera HP untuk presensi wajah cepat tanpa sentuhan.")
add_bullet("Langkah 2 (+1 Detik - Tercatat Otomatis di Aplikasi & Notifikasi Suara): Kehadiran siswa langsung tercatat otomatis di aplikasi sekolah (database lokal) secara real-time, disertai notifikasi suara konfirmasi: 'Absensi Berhasil!'.")
add_bullet("Langkah 3 (+3 Detik - Notifikasi WhatsApp ke Orang Tua): WhatsApp Gateway sekolah secara otomatis mengirim konfirmasi ke ponsel orang tua: 'Anak Anda telah hadir di kelas pukul 06.45.' Orang tua merasa tenang.")
add_bullet("Langkah 4 (07:00 WIB & Akhir Periode - Rekap Otomatis & Guru Mengajar): Guru memantau kehadiran rombel lewat tablet/HP dan fokus mengajar tanpa buku kertas. Rekapitulasi bulanan dan semester siap dicetak 1-klik ber-kop resmi.")

# Section 5: Perbandingan
add_heading_1("5. Perbandingan Nyata Sebelum vs Sesudah SISKEDIK")
table_comp = doc.add_table(rows=6, cols=3)
table_comp.alignment = WD_TABLE_ALIGNMENT.CENTER
table_comp.style = 'Table Grid'
comp_data = [
    ("Aspek Operasional", "Sistem Konvensional / Fingerprint Lama", "Bersama SISKEDIK"),
    ("Kecepatan & Higienitas", "Antrean lambat, sentuhan fisik, sering error saat jari kotor/basah.", "Presensi wajah tanpa sentuh (< 1 detik), cepat dan higienis."),
    ("Waktu Guru", "Guru sibuk memanggil dan mencatat manual di buku setiap pagi.", "Presensi otomatis terdata di HP, guru fokus penuh mengajar."),
    ("Informasi Orang Tua", "Wali murid cemas, tidak ada kepastian kabar kedatangan anak.", "Notifikasi WhatsApp otomatis terkirim langsung ke HP orang tua."),
    ("Rekapitulasi Bulanan", "Staf TU lembur berhari-hari menghitung kehadiran untuk rapor.", "Rekap 1–31 hari dan semester ber-kop resmi otomatis terbit 1-klik."),
    ("Biaya Operasional", "Tarif sewa awan bulanan per siswa yang membebani kas sekolah.", "Investasi server lokal mandiri tanpa biaya langganan bulanan.")
]
for i, row in enumerate(comp_data):
    for j, val in enumerate(row):
        c = table_comp.cell(i, j)
        c.paragraphs[0].text = val
        if i == 0:
            c.paragraphs[0].runs[0].font.bold = True
            c.paragraphs[0].runs[0].font.size = Pt(9.5)
        else:
            c.paragraphs[0].runs[0].font.size = Pt(9)

doc.add_paragraph().paragraph_format.space_after = Pt(6)

# Section 6: Manfaat 4 Pilar
add_heading_1("6. Manfaat Nyata untuk 4 Pilar Sekolah")
add_bullet("Bagi Kepala Sekolah & Yayasan: Kedisiplinan terpantau transparan dan akurat tanpa beban biaya langganan bulanan.")
add_bullet("Bagi Guru & Wali Kelas: Bebas dari beban administratif mencatat dan menghitung rekap bulanan; pemantauan rombel praktis via smartphone.")
add_bullet("Bagi Orang Tua / Wali Murid: Ketenangan karena mendapat konfirmasi WhatsApp otomatis waktu kehadiran anak.")
add_bullet("Bagi Peserta Didik: Pengalaman presensi yang tertib dan praktis dengan sapaan audio nama sendiri, serta portal mandiri cek kehadiran via NISN.")

# Section 7: Spesifikasi Teknis
add_heading_1("7. Spesifikasi Teknis")
add_bullet("Sistem Operasi: Windows 10 / Windows 11 (64-bit).", "OS Server: ")
add_bullet("Minimal Intel Celeron / Core i3 / AMD Ryzen, RAM 4 GB, kapasitas disk 2 GB.", "Perangkat Server: ")
add_bullet("Webcam internal atau Webcam USB eksternal 720p / 1080p.", "Kamera: ")
add_bullet("Router WiFi lokal atau Hotspot internal komputer server.", "Jaringan: ")
add_bullet("Peramban standar (Chrome, Edge, Safari) pada smartphone Android, iOS, atau laptop.", "Klien Guru & Siswa: ")

# Section 8: FAQ
add_heading_1("8. Pertanyaan Umum (FAQ)")
add_paragraph("Q: Apakah presensi wajah membutuhkan akses internet?", bold_prefix="")
add_paragraph("A: Tidak. Sistem pengenalan wajah AI beroperasi 100% secara offline di komputer lokal sekolah.", italic=True)

add_paragraph("Q: Bagaimana siswa dan guru mengakses portal?", bold_prefix="")
add_paragraph("A: Cukup membuka peramban web pada smartphone yang terhubung ke jaringan lokal server tanpa perlu instalasi aplikasi.", italic=True)

add_paragraph("Q: Apakah pengiriman notifikasi WhatsApp aman?", bold_prefix="")
add_paragraph("A: Aman. Pengiriman pesan diatur dengan antrean jeda dinamis 3-7 detik per pesan untuk menjaga keamanan nomor sekolah.", italic=True)

add_paragraph("Q: Bagaimana cara pemesanan dan aktivasi lisensi?", bold_prefix="")
add_paragraph("A: Hubungi WhatsApp WanDrone APP di nomor 0851-7500-9498 untuk aktivasi lisensi resmi dan pendampingan implementasi.", italic=True)

doc_path = base_dir / "Backup_Informasi_Web_SISKEDIK.docx"
doc.save(str(doc_path))
print(f"[OK] Backup_Informasi_Web_SISKEDIK.docx generated ({os.path.getsize(doc_path)} bytes)!")
