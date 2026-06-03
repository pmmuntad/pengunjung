# 📋 Panduan Setup Buku Tamu PMM UNTAD

## 🗂️ File yang Tersedia
- `index.html` — Halaman utama (Buku Tamu + Admin Dashboard)
- `Code.gs`    — Backend Google Apps Script
- `README.md`  — Panduan ini

---

## ⚡ Langkah Setup (±10 Menit)

### 1. Buat Google Spreadsheet
1. Buka https://sheets.google.com
2. Buat spreadsheet baru, beri nama **"Buku Tamu PMM UNTAD"**
3. Salin **ID Spreadsheet** dari URL:
   ```
   https://docs.google.com/spreadsheets/d/ **INI_ID_NYA** /edit
   ```

### 2. Setup Google Apps Script
1. Buka https://script.google.com
2. Klik **"+ Proyek Baru"**
3. Hapus kode default, tempel isi `Code.gs`
4. Ganti baris ini dengan ID spreadsheet kamu:
   ```javascript
   const SPREADSHEET_ID = 'GANTI_DENGAN_ID_SPREADSHEET_KAMU';
   ```
5. Simpan (**Ctrl+S**), beri nama proyek misal *"PMM UNTAD Backend"*

### 3. Inisialisasi Sheet (Opsional)
1. Di Apps Script, pilih fungsi `initSheets` dari dropdown
2. Klik ▶️ Jalankan — ini akan membuat sheet dengan header yang benar
3. Beri izin akses saat diminta

### 4. Deploy sebagai Web App
1. Klik **Deploy → Deployment baru**
2. Klik ⚙️ → pilih **Aplikasi web**
3. Isi konfigurasi:
   - **Deskripsi**: Buku Tamu PMM UNTAD
   - **Execute as**: Me (akun Google kamu)
   - **Who has access**: Anyone ← **PENTING!**
4. Klik **Deploy**
5. Izinkan akses saat diminta
6. **Salin URL Web App** yang muncul

### 5. Konfigurasi `index.html`
Buka `index.html`, cari baris berikut dan ganti:
```javascript
const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/GANTI_DENGAN_URL_WEB_APP_KAMU/exec';
```
Contoh hasil:
```javascript
const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbxABC123DEF456/exec';
```

Juga ganti PIN admin (opsional):
```javascript
const ADMIN_PIN = '123456'; // Ganti dengan PIN yang kamu inginkan
```

### 6. Deploy ke GitHub Pages
1. Buat repository baru di GitHub
2. Upload `index.html`
3. Pergi ke **Settings → Pages**
4. Source: **Deploy from a branch → main → / (root)**
5. Klik **Save**
6. URL akan tersedia di `https://username.github.io/nama-repo/`

---

## 🔄 Update Apps Script
Jika ada perubahan kode di `Code.gs`:
1. Buka Apps Script
2. Edit kode
3. **Deploy → Manage deployments → Edit (✏️) → New version → Deploy**

---

## 📊 Fitur Admin Dashboard
- **PIN default**: `123456`
- **Statistik**: Harian / Mingguan / Bulanan / Tahunan
- **Chart**: Trafik per jam & distribusi keperluan
- **Filter**: Status (Pending/Selesai) & Keperluan
- **Search**: Nama, NIM, keperluan, deskripsi
- **Aksi**: Tandai Selesai/Pending, buka WA langsung, lihat detail
- **Rating**: Rata-rata & jumlah penilaian dari tamu

---

## 🔧 Troubleshooting

### Data tidak tersimpan
→ Pastikan URL Apps Script sudah benar di `index.html`
→ Pastikan "Who has access" di-set ke **Anyone**

### CORS Error
→ Apps Script dengan `mode: 'no-cors'` sudah ditangani otomatis
→ Pastikan deploy ulang setelah edit kode

### Sheet kosong
→ Jalankan fungsi `initSheets()` di Apps Script Editor

---

## 📝 Catatan
- Data tersimpan di Google Spreadsheet milik akun Google kamu
- Buku tamu ini gratis sepenuhnya (Apps Script free tier)
- Tidak ada limit pengunjung untuk form tamu
- Admin hanya bisa akses dari browser dengan PIN

---
*Dibuat untuk PMM Universitas Tadulako · Palu, Sulawesi Tengah*