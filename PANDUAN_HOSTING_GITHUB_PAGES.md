# 🌐 Panduan Mengaktifkan GitHub Pages (Gratis Selamanya Tanpa Batas)

Aplikasi **Hitung-Laporan** ini 100% berjalan di sisi browser client (*Client-Side Web App*). Seluruh proses hitung uang, Dark Mode, simpan draft (*localStorage*), export dokumen Word (`.docx`), dan export PDF (`.pdf`) berjalan langsung di perangkat pengguna tanpa memerlukan server backend.

Oleh karena itu, aplikasi ini **SANGAT COCOK & SEMPURNA** di-hosting menggunakan **GitHub Pages**:
- ✅ **100% Gratis Selamanya** (tidak ada kuota bulanan seperti batas 500 jam / $5 di Railway).
- ✅ **Tidak Pernah Tidur / Sleep** (langsung terbuka seketika tanpa loading cold start).
- ✅ **Global CDN Cepat & Aman** (otomatis HTTPS / SSL resmi dari GitHub).

---

## 🚀 Cara Mengaktifkan GitHub Pages (Hanya 3 Langkah Cepat)

1. **Buka Pengaturan Repository Anda di GitHub**:
   Klik link ini langsung:  
   👉 **[https://github.com/KnapQiProton/Hitung-Laporan/settings/pages](https://github.com/KnapQiProton/Hitung-Laporan/settings/pages)**

2. **Atur Sumber Publikasi (Build and deployment)**:
   - Pada bagian **Source**, pilih opsi: **Deploy from a branch**.
   - Pada bagian **Branch**:
     - Pilih branch: **`main`**
     - Pilih folder: **`/(root)`**
   - Klik tombol **Save**.

3. **Selesai! Tunggu Sekitar 1 Menit**:
   - GitHub akan otomatis mempublikasikan website Anda.
   - Website resmi Anda akan aktif dan bisa diakses oleh siapapun di link:  
     👉 **[https://knapqiproton.github.io/Hitung-Laporan/](https://knapqiproton.github.io/Hitung-Laporan/)**

---

## 💡 Keuntungan GitHub Pages Dibandingkan Railway untuk Aplikasi Ini

| Fitur | GitHub Pages | Railway Free Tier |
|---|---|---|
| **Biaya** | Gratis Selamanya | Ada batas kredit / jam per bulan |
| **Server Sleep** | Tidak pernah sleep (Instan) | Bisa sleep jika kuota habis |
| **Maintenance** | Nol (Otomatis dari repo GitHub) | Perlu pantau server container |
| **Keamanan** | HTTPS resmi dari GitHub | HTTPS Railway |
| **Update Otomatis** | Cukup `git push`, web otomatis ter-update | Perlu build container Docker/NPM |
