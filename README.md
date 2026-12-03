# Sistem Administrasi Sekolah — SMP Nurul Abror Al-Robbaniyin

Portal web statis berbasis **React + Vite** (dihosting gratis di **GitHub Pages**) dengan database **Google Sheets** dan API aman bertoken di **Google Apps Script** (`src/gas/Code.gs`).

## Cara Memasang di GitHub Pages (Otomatis)
1. Unggah seluruh proyek ini ke repositori GitHub Anda (branch `main`).
2. Di GitHub, buka **Settings > Pages**.
3. Pada bagian **Build and deployment > Source**, pilih **GitHub Actions**.
4. Workflow `.github/workflows/deploy.yml` akan otomatis membangun (`npm run build`) dan menerbitkan situs statis Anda.

## Cara Memasang Backend (`src/gas/Code.gs`) di Google Sheets
1. Buka file **Spreadsheet Salinan** Anda > **Ekstensi > Apps Script**.
2. Ganti isi `Code.gs` dengan isi file `src/gas/Code.gs`, lalu simpan (`Ctrl+S`).
3. Buka **Project Settings (ikon gerigi) > Script Properties**, lalu isi:
   - `PIN_ADMIN`: PIN khusus Admin/TU
   - `PIN_PORTAL`: PIN untuk Guru / Kepala Sekolah / Operator Kesiswaan
4. Di editor Apps Script, pilih fungsi `setupTahap1` lalu klik **Run** (sekali saja).
5. Klik **Deploy > Manage Deployments > Edit > Versi Baru** (akses: **Anyone / Siapa saja**, jalankan sebagai: **Me**), lalu salin URL berakhiran `/exec`.
6. Buka situs GitHub Pages Anda, tempel URL `/exec` di bagian **Atur URL**, uji koneksi, lalu masuk menggunakan **Email Google terdaftar** dan **PIN**.
