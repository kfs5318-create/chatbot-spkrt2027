# Chatbot Telegram RAG Pedoman Pencacahan BPS

Asisten tanya jawab berbasis **Retrieval-Augmented Generation (RAG)** di Telegram untuk membantu Petugas Pendataan Lapangan (PPL/PML) BPS mencari aturan, konsep definisi, dan studi kasus langsung dari dokumen PDF Buku Pedoman Pencacahan maupun Surat Penegasan.

---

## Fitur Utama
* **Berbasis Dokumen Resmi:** Menjawab pertanyaan berdasarkan isi PDF di folder `dokumen/` lengkap dengan rujukan sumber/halaman.
* **Panel Kontrol Admin (Windows):** Dilengkapi antarmuka grafis (`app_gui.py`) untuk menyalakan/mematikan bot, memantau log real-time, memproses ulang PDF, dan mengganti API Key/Token tanpa membuka terminal.
* **Database Vektor Lokal:** Menggunakan ChromaDB lokal sehingga tidak memerlukan biaya langganan database cloud.
* **Siap Deploy 24 Jam:** Mendukung instalasi di PC Windows kantor maupun deployment latar belakang (`systemd`) di VPS Linux (Ubuntu/Debian).

---

## Prasyarat Sebelum Instalasi
1. **Python 3.10 atau lebih baru** (untuk Windows, pastikan mencentang **"Add python.exe to PATH"** saat instalasi).
2. **Gemini API Key** dari [Google AI Studio](https://aistudio.google.com/).
3. **Token Bot Telegram** yang dibuat melalui akun resmi **@BotFather** di Telegram.
4. File **PDF Pedoman Pencacahan / Penegasan** (pastikan PDF berformat teks yang bisa di-copy, bukan hasil scan gambar mentah).

---

## Panduan Instalasi & Penggunaan di Windows (Dengan Panel Admin)

### 1. Unduh Proyek
* **Cara Paling Mudah:** Klik tombol hijau **`<> Code`** di halaman ini -> pilih **Download ZIP** -> ekstrak ke folder komputer Anda (misalnya `D:\RAG\chatbot-bps-rag`).
* **Via Git:**
  ```powershell
  git clone https://github.com/kfs5318-create/chatbot-spkrt2027.git
  cd chatbot-spkrt2027
  ```

### 2. Buat Ruang Kerja Virtual (`.venv`) & Instal Library
Buka **PowerShell** di dalam folder proyek (ketik `powershell` pada address bar File Explorer lalu tekan Enter), kemudian jalankan perintah berikut secara berurutan:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```
*(Jika muncul error kebijakan eksekusi skrip di PowerShell, jalankan `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser` lalu ulangi `.venv\Scripts\Activate.ps1`).*

### 3. Siapkan File Konfigurasi (`.env`)
1. Salin file `.env.example` dan ubah namanya menjadi **`.env`**.
2. Buka file `.env` dan isi `GEMINI_API_KEY` serta `TELEGRAM_BOT_TOKEN` Anda.

### 4. Masukkan PDF Pedoman & Jalankan Panel Kontrol Admin
1. Masukkan file PDF pedoman ke dalam folder **`dokumen/`**.
2. Klik ganda file **`Panel_Admin_BPS.bat`** untuk membuka Panel Kontrol Admin.
3. Buka tab **Dokumen Pedoman** -> klik tombol **Proses Ulang PDF (Ingest)** dan tunggu hingga selesai.
4. Kembali ke tab **Kontrol Bot & Log** -> klik **Jalankan Bot**.
5. Buka Telegram, cari username bot Anda, klik **Start**, dan mulai ajukan pertanyaan.

---

## Panduan Deployment 24 Jam di VPS Linux (Ubuntu / Debian)

Gunakan metode ini jika ingin bot tetap aktif 24 jam penuh tanpa bergantung pada komputer kantor yang menyala.

### 1. Instal Kebutuhan Dasar di VPS
Login ke VPS via SSH (`ssh root@IP_VPS_ANDA`), lalu jalankan:
```bash
apt update && apt upgrade -y
apt install python3 python3-pip python3-venv git -y
```

### 2. Clone Repositori & Setup Environment
```bash
git clone https://github.com/username-anda/nama-repo-anda.git
cd nama-repo-anda
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 3. Konfigurasi `.env` & Proses Dokumen PDF
Pastikan file PDF pedoman sudah ada di folder `dokumen/`, lalu buat file `.env`:
```bash
cp .env.example .env
nano .env
```
Isi `GEMINI_API_KEY` dan `TELEGRAM_BOT_TOKEN`, lalu simpan (**Ctrl + O** -> **Enter** -> **Ctrl + X**). Setelah itu jalankan pengindeksan dokumen:
```bash
python ingest.py
```

### 4. Jalankan Otomatis 24 Jam Menggunakan `systemd`
1. Buat file service baru:
   ```bash
   nano /etc/systemd/system/bot-bps.service
   ```
2. Tempelkan konfigurasi berikut (sesuaikan path jika Anda tidak login sebagai `root`):
   ```ini
   [Unit]
   Description=Chatbot Telegram RAG BPS
   After=network.target

   [Service]
   User=root
   WorkingDirectory=/root/nama-repo-anda
   ExecStart=/root/nama-repo-anda/.venv/bin/python /root/nama-repo-anda/bot.py
   Restart=always
   RestartSec=5

   [Install]
   WantedBy=multi-user.target
   ```
3. Simpan (**Ctrl + O** -> **Enter** -> **Ctrl + X**), lalu aktifkan layanan:
   ```bash
   systemctl daemon-reload
   systemctl enable bot-bps
   systemctl start bot-bps
   ```
4. Cek apakah bot sudah berjalan normal:
   ```bash
   systemctl status bot-bps
   ```

---

## Pemeliharaan Rutin
* **Menambah Surat Penegasan Baru:** Masukkan PDF baru ke folder `dokumen/` -> matikan bot sementara -> jalankan `python ingest.py` (atau klik tombol **Proses Ulang PDF** di Panel Admin) -> nyalakan kembali bot.
* **Kuota Harian Gemini Habis (`429 RESOURCE_EXHAUSTED`):** Ganti `GEMINI_API_KEY` di file `.env` (atau lewat tab **Pengaturan API & Token** di Panel Admin) dengan API Key dari akun Google cadangan, lalu restart bot.
