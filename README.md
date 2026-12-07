# 💰 WA Finance Tracker (Gemini AI + Google Sheets)

Sistem pencatat keuangan pribadi otomatis berbasis **WhatsApp**, **Google Apps Script**, **Gemini AI**, dan **Google Sheets**. Cukup kirim pesan teks santai melalui WhatsApp—AI akan mengekstrak transaksi, mengklasifikasikannya ke kategori yang tepat, menyimpannya secara kronologis di Google Sheets, dan membalas ringkasan saldo secara langsung.

---

## ✨ Fitur Utama

* **Input Bahasa Natural & Multi-Transaksi:** Catat satu atau banyak transaksi sekaligus dalam satu chat (mendukung nominal santai seperti `38rb`, `200k`, `1,5jt` serta tanggal spesifik seperti `kemarin` atau `tanggal 4/12`).
* **Klasifikasi Kategori Otomatis:** Memisahkan transaksi ke dalam kelompok **Kebutuhan** (*Kebutuhan Rutin*, *Kebutuhan Mendadak*), **Keinginan** (*Makan (+Minum)*, *Belanja dan Njajan*, *Lainnya*), **Pengeluaran Luput**, **Simpanan**, dan **Pemasukan**.
* **Koreksi Saldo & Pengeluaran Luput:** Ketik sisa uang aktual di dompet/rekening (misal `saldo asli tinggal 250rb`) untuk menghitung selisih otomatis dan mencatatnya sebagai *Pengeluaran Luput / Tidak Tergolong*.
* **Kueri Data via Chat:** Tampilkan rincian transaksi atau rekap bulan tertentu langsung dari WhatsApp (misal `pengeluaran kebutuhan`, `list pemasukan`, `pengeluaran makan bulan november`, atau `rekap november`).
* **Manajemen Spreadsheet Otomatis:**
  * **Auto-Sort Kronologis:** Data di `Log_WA` dan seluruh tab bulanan selalu terurut dari tanggal terlama ke terbaru.
  * **Auto-Expand Baris `FILTER`:** Otomatis menyisipkan baris cadangan sebelum slot `FILTER` penuh tanpa memicu error *formula deret*.
  * **Auto-Create Tab Bulan & Tahun Baru:** Saat ada transaksi di bulan/tahun baru, skrip otomatis menduplikasi tab terbaru, memindahkannya ke paling kiri, dan memperbarui seluruh rentang `DATE(...)` pada rumus `FILTER` dan `SUMIFS` (termasuk perhitungan tahun kabisat).
* **Fallback Model Gemini:** Otomatis berpindah ke model cadangan (`gemini-2.5-flash` → `gemini-2.5-flash-lite` → `gemini-2.0-flash`) jika API mengalami kepadatan (`429`/`503`).

---

## 🏗️ Arsitektur Sistem

```text
[WhatsApp]
    │  (Notifikasi pesan masuk)
    ▼
[AutoResponder for WA]
    │  (HTTP POST JSON ke Web App URL)
    ▼
[Google Apps Script (Webhook doPost)]
    ├──► [Gemini API] ──► Ekstraksi intent, tanggal, kategori, & nominal (JSON)
    └──► [Google Sheets]
            ├── Tab Log_WA       (Database mentah kronologis)
            └── Tab BULAN TAHUN  (Dashboard otomatis via SORT + FILTER + SUMIFS)
    │
    ▼
[Balasan Ringkasan / Daftar Transaksi ke WhatsApp]
```

---

## 💬 Contoh Perintah WhatsApp

| Tujuan | Contoh Pesan WA |
| :--- | :--- |
| **Catat 1 transaksi** | `makan gacoan 38rb` |
| **Catat banyak transaksi & tanggal** | `tanggal 4/12 pemasukan 200k dari mama`<br>`kemarin bensin 30rb`<br>`tadi es teh 5rb` |
| **Catat pengeluaran lupa list** | `lupa catat 25rb` / `pengeluaran luput 40k` |
| **Cocokkan dengan saldo asli** | `saldo asli tinggal 300rb` |
| **Cek ringkasan bulan aktif** | `saldo` / `rekap` / `sisa` |
| **Cek ringkasan bulan tertentu** | `rekap november` / `saldo bulan lalu` |
| **Lihat rincian per kategori** | `pengeluaran kebutuhan` / `pengeluaran makan` / `list pemasukan` |
| **Filter periode spesifik** | `pengeluaran keinginan bulan november` / `semua pengeluaran hari ini` |

---

## 📊 Struktur Google Sheets

1. **`Log_WA`** — Menyimpan seluruh transaksi secara kronologis dengan 6 kolom:
   `Tanggal` | `Kelompok` | `Kategori` | `Item` | `Nominal` | `Pesan Asli`
2. **Tab Bulanan (contoh: `DESEMBER 2026`)** — Menarik data otomatis dari `Log_WA` berdasarkan rentang tanggal bulan tersebut:
   * **Kolom `A:E` (`Rincian Keluar`):** Blok kategori pengeluaran bertanggal (`d/m`), termasuk `Pengeluaran Lain; Tidak Tergolong; Pengeluaran Luput`, `Simpanan`, dan total per kelompok di kolom `E`.
   * **Kolom `G:I` (`Rincian Masuk` & Ringkasan):** Daftar pemasukan bertanggal (`G` Tanggal, `H` Item, `I` Nominal) diikuti ringkasan `Pemasukan Bulan Ini`, `Pengeluaran Bulan Ini`, dan `Sisa`.

> **Template Google Sheets:** [Klik di sini untuk menyalin template spreadsheet](https://docs.google.com/spreadsheets/d/GANTI_DENGAN_ID_TEMPLATE_KOSONG/copy)

---

## 🚀 Panduan Instalasi & Setup

### Prasyarat
* Akun Google (Google Sheets & Apps Script).
* API Key Gemini gratis dari [Google AI Studio](https://aistudio.google.com/).
* Aplikasi **AutoResponder for WA** (Android) dengan fitur *Connect to own server (Web Server)*.

### 1. Siapkan Spreadsheet & Apps Script
1. Salin template Google Sheets di atas ke Google Drive kamu.
2. Buka menu **Ekstensi → Apps Script**.
3. Salin kode dari [`src/Kode.gs`](src/Kode.gs) lalu tempel ke editor Apps Script.
4. Buka **Pengaturan Proyek (ikon roda gigi) → Properti Skrip → Tambahkan properti skrip**:
   * **Properti:** `GEMINI_API_KEY`
   * **Nilai:** API key Gemini milikmu.
5. Simpan proyek (**Ctrl+S**).

### 2. Deploy sebagai Web App
1. Klik **Terapkan (Deploy) → Deployment baru (New deployment)**.
2. Pilih jenis **Aplikasi web (Web app)**.
3. Atur konfigurasi:
   * **Jalankan sebagai:** `Saya (Me)`
   * **Yang memiliki akses:** `Siapa saja (Anyone)`
4. Klik **Terapkan**, berikan izin akses, lalu salin **URL Aplikasi web** (berakhiran `/exec`).

### 3. Hubungkan ke AutoResponder for WA
1. Buka **AutoResponder for WA** dan pastikan izin **Akses Notifikasi** sudah aktif.
2. Buat rule baru (`+`):
   * **Received message:** `*`
   * **Reply message:** centang **Connect to own server**, lalu tempel **URL Aplikasi web (`/exec`)**.
   * **Receiver & Specific contacts:** kunci rule hanya ke nama kontak atau grup khusus keuangan agar pesan pribadi lain tidak memicu webhook.
3. Simpan rule lalu uji dengan mengirim pesan `saldo`.

---

## 📁 Struktur Repositori

```text
wa-finance-tracker-gemini/
├── src/
│   └── Kode.gs           # Logika utama webhook, Gemini AI, & otomatisasi Sheets
├── assets/               # Screenshot demo chat WA & spreadsheet (opsional)
├── .gitignore
└── README.md
```

---

## 📄 Lisensi

Proyek ini dirilis menggunakan lisensi [MIT](LICENSE) — bebas digunakan dan dimodifikasi untuk kebutuhan pribadi maupun pengembangan lebih lanjut.