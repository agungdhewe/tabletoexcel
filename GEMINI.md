# Project Context: Generic HTML Table to Excel Exporter (`rust_xlsxwriter` + WASM)

## Objective
Build a reusable, CSP-safe (`script-src 'self' 'wasm-unsafe-eval'`) WebAssembly module using Rust (`rust_xlsxwriter` + `wasm-bindgen`) and a thin ES Module wrapper (`tableToExcel.mjs`) that exports any HTML `<table>` into a styled `.xlsx` file.
The Rust layer must remain completely generic so future HTML tables only need `data-*` attributes without recompiling Rust.

---

## Tech Stack & Constraints
- **Rust Crate:** `rust_xlsxwriter` (with `features = ["wasm"]`), `wasm-bindgen`, `serde`, `serde-wasm-bindgen`
- **Build Target:** `wasm32-unknown-unknown` via `wasm-pack build --target web`
- **Frontend Architecture:** Vanilla ES Modules (`.mjs`), no bundler required, strict CSP compatible (no `eval()` or `new Function()`).
- **Output Directory:** Compile WASM artifacts into `./dist/excel_exporter/` (ready to be copied to `public/libs/excel_exporter/`).

---

## Directory Structure to Create
```text
.
├── Cargo.toml
├── src/
│   └── lib.rs
├── wrapper/
│   └── tableToExcel.mjs
├── demo/
│   └── index.html
├── examples/
│   ├── dataview.html
│   ├── dataview.mjs
│   └── dataview.css
└── GEMINI.md
```

---

## Implementation Specifications

### 1. `Cargo.toml`

Konfigurasi proyek sebagai `cdylib` agar dapat dikompilasi ke WebAssembly dengan ukuran biner seminimal mungkin.

#### Dependencies
| Crate | Version | Features | Keterangan |
| :--- | :--- | :--- | :--- |
| `rust_xlsxwriter` | `0.80` | `["wasm"]` | Engine utama pembuat file `.xlsx` tanpa ketergantungan OS filesystem/clock |
| `wasm-bindgen` | `0.2` | - | Bridge interoperabilitas antara Rust dan JavaScript |
| `serde` | `1.0` | `["derive"]` | Serialisasi & deserialisasi struct payload JSON |
| `serde-wasm-bindgen` | `0.6` | - | Konversi `JsValue` langsung ke struct Rust |

#### Release Profile Optimization (`[profile.release]`)
- `opt-level = "z"` — Optimasi ukuran biner terkecil.
- `lto = true` — *Link-Time Optimization* lintas crate.
- `codegen-units = 1` — Optimasi maksimal dalam satu unit kompilasi.
- `strip = true` — Hapus simbol debug dari biner `.wasm`.

---

### 2. `src/lib.rs` (Generic Rust Exporter)

Ekspos satu fungsi publik:

```rust
#[wasm_bindgen]
pub fn export_html_table(config_js: JsValue) -> Result<Vec<u8>, JsValue>
```

#### A. Pengaturan Worksheet & Kolom
- **`sheet_name` (`String`):** Nama tab worksheet pada file Excel.
- **`freeze_rows` (`Option<u32>`):** Mengunci baris teratas (`set_freeze_panes`) apabila nilai `> 0`.
- **`col_widths` (`Vec<Option<f64>>`):**
  - Gunakan nilai eksplisit jika tersedia pada indeks kolom terkait.
  - Jika `None`, hitung lebar otomatis berdasarkan panjang karakter terpanjang pada kolom tunggal tersebut, dibatasi (*clamped*) antara `10.0` hingga `50.0`.

#### B. Pelacakan Grid (`colspan` & `rowspan`)
- Gunakan `HashSet<(u32, u16)>` untuk mencatat koordinat sel yang sudah terisi akibat penggabungan sel sebelumnya.
- Jika `colspan > 1` atau `rowspan > 1`, tulis nilai dan format menggunakan `worksheet.merge_range(r_start, c_start, r_end, c_end, &value, &format)`.

#### C. Penanganan Tipe Data Sel (`data_type`)
| Nilai `data_type` | Method `rust_xlsxwriter` | Perilaku |
| :--- | :--- | :--- |
| `"number"` | `write_number_with_format` | Parse string angka standar (`f64`); fallback ke `write_string_with_format` jika gagal parse |
| `"formula"` | `write_formula_with_format` | Tulis formula Excel (misal: `=SUM(C3:C10)`) |
| `"text"` / `None` | `write_string_with_format` | Tulis sebagai string mentah (mencegah kode seperti `"110100"` berubah menjadi angka) |

#### D. Mapping Styling (`Format`)
- **Tipografi:** `bold` (`set_bold`), `italic` (`set_italic`), `wrap` (`set_text_wrap`), `font_size` (`set_font_size`), `num_format` (`set_num_format`).
- **Perataan:**
  - `align`: `"left"` | `"center"` | `"right"`
  - `valign`: `"top"` | `"middle"` | `"bottom"`
- **Warna:** `bg_color` dan `font_color` menerima string hex `#RRGGBB` dan dikonversi menjadi `Color::RGB(u32)`.
- **Border:**
  - Shorthand semua sisi: `border`
  - Per sisi: `border_top`, `border_bottom`, `border_left`, `border_right`
  - Nilai yang didukung: `"thin"`, `"medium"`, `"thick"`, `"double"`, `"dashed"`, `"none"`.

---

### 3. `wrapper/tableToExcel.mjs` (DOM Extractor & Locale Parser)

Ekspos fungsi utama:

```javascript
export async function tableToExcel(tableSelector, options = {})
```

#### A. Siklus Hidup & Ekstraksi DOM
1. **Lazy Initialization:** Panggil `await init()` dari glue JS WebAssembly hanya sekali saat pemanggilan export pertama.
2. **Konfigurasi Tabel (`<table>`):** Baca `data-filename`, `data-sheet`, `data-freeze-rows`, dan `data-locale` (default `"id-ID"`).
3. **Lebar Kolom:** Ambil `data-width` dari elemen `<colgroup><col data-width="..."></colgroup>`, atau fallback ke sel baris pertama jika `<colgroup>` tidak ada.
4. **Filter Elemen:** Abaikan baris `<tr>` atau sel `<th>`/`<td>` yang memiliki atribut `data-export-ignore="true"`.
5. **Pewarisan Atribut (*Inheritance*):** Setiap sel `<th>`/`<td>` mewarisi atribut `data-*` dari induk `<tr>`-nya apabila tidak didefinisikan secara spesifik di sel tersebut.

#### B. Daftar Atribut HTML yang Didukung
| Atribut HTML | Target Element | Contoh Nilai | Fungsi |
| :--- | :--- | :--- | :--- |
| `data-filename` | `<table>` | `"Laporan_Ledger"` | Nama file output `.xlsx` |
| `data-sheet` | `<table>` | `"Ledger Summary"` | Nama worksheet |
| `data-freeze-rows` | `<table>` | `"2"` | Jumlah baris header yang dikunci |
| `data-locale` | `<table>`, `<tr>`, `<td>` | `"id-ID"` / `"en-US"` | Format parsing angka sumber di DOM |
| `data-width` | `<col>`, `<th>`, `<td>` | `"25"` | Lebar kolom Excel |
| `data-height` | `<tr>` | `"24"` | Tinggi baris Excel |
| `data-type` | `<tr>`, `<td>` | `"number"` / `"formula"` / `"text"` | Tipe data sel di Excel |
| `data-format` | `<tr>`, `<td>` | `"#,##0.00"` | Format tampilan angka/tanggal di Excel |
| `data-value` | `<td>` | `"1500000"` | Override nilai selain `innerText` |
| `data-bold` / `data-italic` | `<tr>`, `<th>`, `<td>` | `"true"` | Cetak tebal / miring |
| `data-wrap` | `<tr>`, `<th>`, `<td>` | `"true"` | Aktifkan *wrap text* |
| `data-align` / `data-valign` | `<tr>`, `<th>`, `<td>` | `"right"` / `"middle"` | Perataan horizontal & vertikal |
| `data-bg` / `data-color` | `<tr>`, `<th>`, `<td>` | `"#2F5597"` / `"#FFFFFF"` | Warna latar belakang & teks |
| `data-size` | `<tr>`, `<th>`, `<td>` | `"11"` | Ukuran font |
| `data-border*` | `<tr>`, `<th>`, `<td>` | `"thin"` / `"double"` | Gaya garis tepi (`border`, `border-top`, dll.) |

#### C. Normalisasi Angka Lokal (`normalizeNumericString(raw, locale)`)
Ketika `data-type="number"` aktif:
1. Bersihkan simbol mata uang dan spasi (misal: `Rp`, `IDR`, `$`, spasi).
2. Konversi format negatif akuntansi dalam tanda kurung: `(1.500.000,00)` → `-1500000.00`.
3. **Jika `locale === "id-ID"` (default):**
   - Hapus seluruh titik pemisah ribuan (`.`).
   - Ubah koma desimal (`,`) menjadi titik desimal standar (`.`).
   - Contoh: `"Rp 15.250.500,75"` → `"15250500.75"`.
4. **Jika `locale === "en-US"`:**
   - Hapus koma pemisah ribuan (`,`) dan pertahankan titik desimal (`.`).
5. **Catatan `num_format`:** String format Excel pada `data-format` tetap menggunakan sintaks standar Excel (`#,##0.00`); aplikasi Excel akan otomatis merender pemisah ribuan/desimal sesuai pengaturan regional perangkat pengguna.
   - **Integer tanpa pemisah ribuan:** gunakan `data-format="0"` (misal: `1500000`).
   - **Desimal dengan pemisah ribuan:** gunakan `data-format="#,##0.00"` (misal: `1,500,000.00`).
   - **Mengatur jumlah digit desimal di belakang koma (integer maupun desimal):** tentukan jumlah `0` setelah titik desimal pada pola format, baik tanpa pemisah (`0.00`, `0.000`) maupun dengan pemisah (`#,##0.0`, `#,##0.000`). Angka integer seperti `1500` dengan `data-format="0.00"` akan tampil sebagai `1500.00`.
   - **Format tanggal:** gunakan `data-format` dengan pola tanggal Excel seperti `"dd/mm/yyyy"`, `"yyyy-mm-dd"`, atau `"dd mmm yyyy"` (misal pada nilai tanggal/serial date Excel atau string tanggal sesuai kebutuhan).

#### D. Download Output
Konversi `Uint8Array` yang dikembalikan Rust menjadi `Blob` dengan MIME type `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` dan picu unduhan file melalui elemen `<a>` sementara.

---

### 4. `demo/index.html`

Buat halaman uji coba berisi tabel laporan keuangan (`#tbl_ledger` dengan `data-locale="id-ID"`) yang mencakup:
- Header bertingkat dengan judul `colspan` serta header kolom berwarna.
- Kode akun bertipe teks (`data-type="text"`).
- Nilai nominal berformat Indonesia pada teks DOM (misal: `15.000.000,00` dan `(250.000,50)`) dengan `data-type="number" data-format="#,##0.00"`.
- Baris total menggunakan formula Excel (`data-type="formula"`) dan garis batas bawah ganda (`data-border-bottom="double"`).
- Tombol export yang memanggil `tableToExcel('#tbl_ledger')`.

---

## Execution & Verification Steps
1. Scaffold `Cargo.toml`, `src/lib.rs`, `wrapper/tableToExcel.mjs`, and `demo/index.html`.
2. Run `cargo check --target wasm32-unknown-unknown` to verify Rust compilation.
3. Run `wasm-pack build --target web --release --out-dir ./dist/excel_exporter` to generate the `.wasm` and `.js` glue files.
4. Copy `wrapper/tableToExcel.mjs` into `./dist/tableToExcel.mjs` with updated relative import path `./excel_exporter/excel_exporter.js`.
5. Verify that all generated files exist in `./dist/` and report the final `.wasm` binary size.
6. Buat contoh penggunaan lengkap pada `examples/dataview.html`, `examples/dataview.mjs`, dan `examples/dataview.css` yang mengimpor `./dist/tableToExcel.mjs` untuk mengekspor tabel data.