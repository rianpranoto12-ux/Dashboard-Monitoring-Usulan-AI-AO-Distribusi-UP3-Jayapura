# Dashboard AO dan AI 2027 · UP3 Jayapura

Aplikasi statis untuk GitHub Pages. Semua jalur file relatif sehingga aplikasi juga dapat dipasang pada subfolder. Tidak perlu memasang Node.js atau membuat token.

## Publikasi

1. Ekstrak ZIP. Periksa apakah katalog, template dan data contoh boleh dibagikan kepada pengunjung situs. Jangan sertakan file operasional, token atau tautan internal.
2. Buat repositori GitHub, misalnya dashboard-2027. Pilih **Add file → Upload files** dan unggah seluruh isi hasil ekstraksi langsung di akar cabang **main**. Pastikan index.html sejajar dengan app.js dan style.css. Simpan dengan **Commit changes**.
3. Buka **Settings → Pages → Build and deployment**. Pilih **Deploy from a branch**, lalu **main** dan **/(root)**. Klik **Save**.
4. Tunggu deployment selesai dan buka **Visit site**. Contoh alamatnya https://USERNAME.github.io/dashboard-2027/
5. Klik **Lihat contoh interaktif**. Tiga usulan simulasi berjumlah Rp31.000.000. Filter AI menghasilkan Rp28.000.000.

## Penggunaan

Klik **Buka Excel** untuk menggunakan file di perangkat. Excel diproses dalam memori browser dan tidak dikirim ke GitHub. Data tidak disimpan setelah halaman ditutup. Lihat [Panduan](Panduan.txt) untuk aturan input, dropdown dan Apps Script opsional.

Menu **Perbarui dari Google Sheets** mengambil XLSX langsung dari Google tanpa login. Jika izin akses atau kebijakan lintas situs browser menghalangi, unduh Excel dari Google Sheets dan gunakan **Buka Excel**. Jangan membuka akses data internal demi fitur ini.

## Pengembangan lokal

Jalankan `python -m http.server 8000` di folder hasil ekstraksi, lalu buka http://localhost:8000/ . Tombol contoh memuat Contoh-Simulasi.xlsx melalui HTTP. Jangan mengganti file contoh di repositori dengan data nyata.

Antarmuka berada di index.html dan style.css. Logika impor, filter serta ekspor berada di app.js. Pembaca Excel menggunakan SheetJS CE 0.20.3 dengan lisensi Apache 2.0 di LICENSE-SheetJS.txt.

Logo PLN dari https://commons.wikimedia.org/wiki/File:Logo_PLN.svg . Logo kiri memakai distribusi.png.
