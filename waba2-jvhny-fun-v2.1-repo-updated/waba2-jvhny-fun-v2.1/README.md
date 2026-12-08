# WABA COEX V2.1 — Subdomain `waba2.jvhny.fun`

Repository lengkap untuk **WABA COEX V2.1** yang di-deploy ke subdomain **`waba2.jvhny.fun`** melalui **GitHub + Cloudflare Pages**, terhubung dengan **Google Sheets** dan **Google Apps Script**.

## Struktur Repository

```text
waba2-jvhny-fun-v2.1/
├── .github/
│   └── workflows/
│       └── deploy-check.yml      # Validasi kelengkapan file repo saat push/PR
├── apps-script/
│   └── Code.gs                   # Backend GAS (Login, Register, Role/Izin Staff, Dedup DB, Sync)
├── assets/
│   └── brand-logo.svg            # Logo default brand (dapat diganti langsung di UI)
├── docs/
│   └── ARCHITECTURE.md           # Dokumentasi alur Readiness Gate & arsitektur sistem
├── index.html                    # Aplikasi web WABA COEX V2.1 + Readiness Gate Download Workbook
└── README.md                     # Panduan setup & penggunaan repository
```

## Fitur Utama V2.1
* **Login, Register & Role/Izin Staff**: Autentikasi email + PIN, alur pendaftaran akun (`PENDING` → `APPROVED` / `REJECTED`), serta izin granular per staff (`canEditLogo`, `canCreateWorkbook`, `canEditRules`).
* **Multi-Brand & Logo Kustom**: Ganti nama brand dan logo (unggah file lokal atau URL) dengan update langsung di antarmuka.
* **Skema 20 Kolom & Deduplikasi DB Master**: Mencatat transaksi ke `ORDER_HISTORY_RAW` dan merekap ke `CUSTOMER_DB` + `MASTER_LOOKUP` dengan otomatis mempromosikan tahun/tanggal order terbaru (`latest_order_year` / `latest_order_date`).
* **Readiness Gate Download Workbook LIVE**: Tombol unduh workbook LIVE (`.xlsx` multi-tab terisi data) dan `Code.gs` terkunci sampai prasyarat data (brand, admin, DB master, rule/batch) terpenuhi di web app.

## Panduan Singkat Deploy ke `waba2.jvhny.fun`
1. **Push ke GitHub**: Upload/push seluruh isi folder repository ini ke repository GitHub Anda.
2. **Hubungkan ke Cloudflare Pages**: Buat project di Cloudflare Pages yang terhubung ke repository ini, lalu tambahkan custom domain **`waba2.jvhny.fun`**.
3. **Pasang Google Apps Script (`Code.gs`)**: Buka spreadsheet Google Sheets target → **Extensions → Apps Script** → tempel isi `apps-script/Code.gs` → **Deploy → New deployment → Web app** (*Execute as: Me*, *Who has access: Anyone*) → salin URL `.../exec`.
4. **Lengkapi Data & Aktifkan Tombol Download**: Buka `https://waba2.jvhny.fun`, hubungkan URL Web App GAS / lengkapi data DB Master & konfigurasi hingga **Readiness Checklist** penuh, lalu unduh Workbook LIVE dan `Code.gs`.
