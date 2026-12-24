# Digimap Weekly Report — Area Dharma & Nentri

Aplikasi web statis untuk membuat laporan mingguan progres toko (**OPS**, **EMS**, dan **PNR**) langsung dari 3 file ekspor, lalu mengekspornya ke **PDF** dan **Excel (.xlsx)**.

## Fitur Utama
- **Auto-deteksi 3 file sekaligus (OPS, EMS, PNR):** Cukup seret 3 file ekspor `.xls` / `.xlsx` ke kotak upload.
- **Ambil bagian atas saja:** Hanya tabel perhitungan progres 43 toko yang dibaca; tabel detail `Data Entry` di bawah otomatis diabaikan.
- **100% Client-Side:** Data toko diproses langsung di browser tanpa dikirim ke server mana pun.
- **Output PDF (A4):** 1 file laporan berkop **Digimap Weekly Report Area Dharma & Nentri**, dibagi rapi per kategori:
  - Halaman 1: **OPS** + ringkasan progres
  - Halaman 2: **EMS** + ringkasan progres
  - Halaman 3: **PNR** + ringkasan progres
- **Output Excel (`.xlsx`):** 1 workbook rapi berisi 3 sheet (`OPS`, `EMS`, `PNR`) dengan format angka/persentase asli dan warna status.

## Menjalankan Secara Lokal
```bash
npm install
npm run dev
```

## Deploy ke GitHub Pages (untuk dipakai 2 orang)
1. Push folder proyek ini ke repository GitHub (branch `main`).
2. Di GitHub, buka **Settings → Pages → Build and deployment → Source** lalu pilih **GitHub Actions**.
3. Workflow `.github/workflows/deploy.yml` akan otomatis build dan menerbitkan link web-nya.
