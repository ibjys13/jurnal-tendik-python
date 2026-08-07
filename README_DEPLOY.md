# 🚀 Panduan Deploy Solusi 1 ke Google Cloud Run & Render (untuk Google Sites)

Solusi ini menggunakan backend Python (`server.py`) yang di-host secara online di **Google Cloud Run** (atau Render.com), lalu di-embed ke dalam Google Sites menggunakan `<iframe>`.

---

## ☁️ OPSI A: Deploy ke Google Cloud Run (Rekomendasi Google Cloud)

Google Cloud Run sangat cocok karena:
- **Free Tier Melimpah**: 2 Juta request pertama per bulan gratis.
- **Auto-Scaling**: Otomatis aktif saat ada pengguna, dan mati saat tidak digunakan (0 cost saat idle).
- **HTTPS & Domain Resmi**: Mendapatkan URL HTTPS aman dari Google.

### Langkah Deploy Cloud Run (1 Komando):

1. Pastikan Anda sudah menginstal dan login di **Google Cloud SDK (`gcloud`)**:
   ```bash
   gcloud auth login
   gcloud config set project ID_PROJECT_GOOGLE_CLOUD_ANDA
   ```

2. Buka terminal di folder `Solusi 1 - Python Cloud Server`, lalu jalankan 1 perintah ini:
   ```bash
   gcloud run deploy aplikasi-generate-jurnal \
     --source . \
     --region asia-southeast2 \
     --allow-unauthenticated
   ```
   *(Catatan: Region `asia-southeast2` adalah Jakarta).*

3. Tunggu 1–2 menit hingga proses build dan deployment selesai.
4. Terminal akan menampilkan **Service URL**, misalnya:
   `https://aplikasi-generate-jurnal-xyz123-et.a.run.app`

---

## ☁️ OPSI B: Deploy ke Render.com (Gratis Tanpa Docker)

1. Upload isi folder ini ke repository **GitHub** Anda.
2. Buka [https://render.com](https://render.com) -> Klik **New +** -> **Web Service**.
3. Hubungkan repository GitHub Anda.
4. Isi konfigurasi:
   - **Environment**: `Python 3`
   - **Build Command**: `pip install -r requirements.txt`
   - **Start Command**: `python server.py`
5. Klik **Create Web Service** dan dapatkan URL instance Render Anda.

---

## 🌐 Langkah Terakhir: Embed URL ke Google Sites

1. Buka website Anda di **Google Sites** ([https://sites.google.com](https://sites.google.com)).
2. Di panel sebelah kanan, pilih menu **Insert (Sisipkan)** -> **Embed (Sematkan)**.
3. Pilih tab **By URL (Melalui URL)**.
4. Masukkan URL hasil deploy dari Google Cloud Run (atau Render):
   `https://aplikasi-generate-jurnal-xyz123-et.a.run.app`
5. Klik **Insert (Sisipkan)**.
6. Sesuaikan ukuran frame di halaman Google Sites Anda.
7. Klik **Publish (Publikasikan)**.

🎉 **Selesai! Aplikasi Generator Jurnal berbasis Python & Cloud Run kini sudah aktif di Google Sites Anda!**
