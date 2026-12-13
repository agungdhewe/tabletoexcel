# Panduan Menjalankan Contoh (Examples & Demo)

Halaman contoh dan demo menggunakan **ES Modules** (`import`) serta memuat biner **WebAssembly** (`.wasm`). Karena pembatasan keamanan CORS pada browser, file HTML tidak dapat dibuka langsung melalui protokol `file://`, melainkan harus dijalankan melalui HTTP server lokal.

---

## 1. Menjalankan Server Lokal dengan Python

Buka terminal di **root direktori proyek** (`tabletoexcel/`), lalu jalankan:

```bash
python3 -m http.server 8080
```

> **Catatan:** Jika port `8080` sudah digunakan oleh aplikasi lain, ganti dengan port lain (misalnya `8000` atau `3000`).

---

## 2. Membuka Halaman di Browser

Setelah server berjalan, buka salah satu URL berikut di browser:

- **Contoh DataView:**  
  `http://localhost:8080/examples/dataview.html`
- **Demo Ledger Lengkap:**  
  `http://localhost:8080/demo/`

Klik tombol **Export Excel** / **Export to Excel (.xlsx)** untuk menguji ekspor tabel ke file `.xlsx`.

---

## 3. Catatan Penting & Troubleshooting

- **Pastikan folder `dist/` sudah ada:**  
  Contoh mengimpor `../dist/tableToExcel.mjs` yang membutuhkan hasil build WASM di `dist/excel_exporter/`. Jika belum ada atau Anda mengubah kode Rust/wrapper, jalankan ulang:
  ```bash
  wasm-pack build --target web --release --out-dir ./dist/excel_exporter
  sed "s|../dist/excel_exporter/excel_exporter.js|./excel_exporter/excel_exporter.js|" wrapper/tableToExcel.mjs > dist/tableToExcel.mjs
  ```
- **Content Security Policy (CSP):**  
  Jika Anda menyalin folder `dist/` ke aplikasi produksi yang menerapkan CSP ketat, pastikan directive `script-src` mengizinkan `'self'` dan `'wasm-unsafe-eval'`.
- **Formula & Nilai Cache:**  
  Untuk sel bertipe `data-type="formula"`, taruh rumus Excel di atribut `data-value` (misal `data-value="=SUM(E2:E4)"`) dan taruh angka hasil tampilan di teks HTML. Dengan begitu, nilai langsung tampil saat file `.xlsx` dibuka di Excel maupun LibreOffice Calc.
