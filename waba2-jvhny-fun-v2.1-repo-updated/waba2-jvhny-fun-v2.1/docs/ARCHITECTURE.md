# Arsitektur WABA COEX V2.1 (`waba2.jvhny.fun`)

## 1. Gambaran Sistem
**WABA COEX V2.1** dirancang sebagai command center operasi WhatsApp Business API (WABA Coex) dan manajemen database pelanggan multi-brand yang di-host di **GitHub + Cloudflare Pages** pada subdomain `waba2.jvhny.fun`, dengan backend **Google Sheets + Google Apps Script (`Code.gs`)**.

## 2. Alur Kontrol & Readiness Gate Workbook LIVE
Fitur kontrol download workbook dirancang agar operator tidak mengunduh file workbook LIVE sebelum konfigurasi inti siap digunakan:
1. **Identitas Brand & Logo**: Nama brand dan logo aktif terkonfigurasi.
2. **Akses Admin Terverifikasi**: Sesi Admin aktif dan terotorisasi.
3. **DB Master Terisi**: Minimal 1 data pelanggan valid (`CUSTOMER_DB` / `ORDER_HISTORY_RAW`) sudah di-ingest dengan normalisasi nomor `62...` dan promosi `latest_order_year`.
4. **Rule Segmen & Batch/Konten**: Konfigurasi aturan segmen dan minimal 1 batch/konten broadcast aktif tersedia.

Selama salah satu syarat belum terpenuhi, tombol **Download Workbook LIVE** berstatus terkunci (`disabled`) beserta indikator item mana yang masih kosong. Setelah seluruh prasyarat terpenuhi, tombol otomatis aktif untuk mengunduh **Workbook LIVE (`.xlsx` multi-tab terisi data)** dan **kode `apps-script/Code.gs`**.

## 3. Catatan Teknis Google Sheets & `.xlsx`
* File `.xlsx` hasil export membawa seluruh tab skema dan data terkini dari aplikasi.
* Kode Google Apps Script (`apps-script/Code.gs`) di-deploy di dalam project **Extensions → Apps Script** pada spreadsheet Google Sheets native di Google Drive.
