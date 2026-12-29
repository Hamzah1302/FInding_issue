# ASTRON GAP Finding • Streamlit v1.1

## Windows
1. Ekstrak seluruh ZIP. Pasang Python 3.11 atau 3.12 bila belum tersedia.
2. Klik dua kali Jalankan.bat. Saat pertama dibuka, instalasi paket membutuhkan internet.
3. Buka http://localhost:8501 jika browser belum terbuka. Biarkan terminal tetap berjalan.
4. Unggah satu Excel .xlsx. Filter status dan lihat detail per baris. Unduh hasil jika ada baris yang diisi. Tutup terminal untuk berhenti.

Alternatif PowerShell dari folder aplikasi

    py -3.11 -m venv .venv
    .\.venv\Scripts\python.exe -m pip install -r requirements.txt
    .\.venv\Scripts\python.exe -m streamlit run app.py

## Data harian
Gunakan format asli Pemalang. Salesman Analysis memiliki header di baris 4 dan data mulai baris 5. W4 harus memuat kata Finding. Sheet CALC_SO dan CALC_DO memakai header di baris 1. Simpan ulang Excel setelah kalkulasi agar nilai rumus tersedia. Aplikasi membaca nilai tersimpan tanpa menghitung ulang formula. Gunakan workbook tepercaya tanpa proteksi atau tanda tangan digital. Batas unggah 40 MB dan ukuran setelah ekstraksi di bawah 250 MB.

Secara default hanya W kosong yang diisi. Untuk mengganti narasi lama pada baris yang valid, aktifkan Ganti finding yang sudah terisi. W yang berisi rumus tidak ditimpa. Filter tampilan tidak membatasi hasil unduhan. Jika tidak ada perubahan, tombol unduh tidak muncul. Baris berstatus Perlu dicek tetap berisi nilai lama atau kosong. Tinjau sebelum reporting. Aplikasi lokal memproses file di memori sesi dan tidak memanggil API AI.

## Latihan
Kedua contoh memiliki periode yang tidak selalu sesuai. Untuk simulasi saja aktifkan Mode contoh dan Ganti finding yang sudah terisi. Semua tanggal per Key dibaca bersama dan hasil diawali LATIHAN_. Hasil uji pada contoh pertama 7 dari 14 baris dan contoh kedua 38 dari 38 baris dapat diisi. File latihan tidak disertakan dalam paket.

## Aturan
- Source B menentukan CALC. Key C cocok dengan KEY2 AI dan periode E harus sama untuk proses harian. Angka N–Q dan T diperiksa terhadap CALC. Remarks V tetap utuh.
- OSTAT AJ membedakan Only in ASTRON dari Exist in Both. Produk dan quantity diidentifikasi dari Q atau R yang bernilai persis Gap. Satu baris dihitung sekali. Satu outlet berulang dalam rincian GAP perlu pemeriksaan.
- Kolom AD dan AE dipasangkan dengan AF dan AG berdasarkan urutan, lalu dijumlahkan per SKU sebelum membandingkan. Hanya SKU berbeda pada outlet bersama yang disebut. Untuk outlet khusus ASTRON semua kode unik dicantumkan.
- PreSeller dan Canvasser mendapat rincian per outlet. DeliveryRep menggunakan jumlah absolut selisih X dan Y per outlet. Satuan karton untuk PreSeller dan DeliveryRep, galon untuk Canvasser. Nama lengkap diambil dari Key.
- Mixed GAP memisahkan transaksi khusus ASTRON dan selisih pada outlet bersama agar tidak dihitung ganda. SKU yang sama pada semua outlet bersama dirangkum sekali. Selisih absolut dihitung per outlet untuk semua persona. Quantity negatif ikut dijumlah dengan tandanya dan diberi catatan. Counter Delivery Man memerlukan konfirmasi order manual. Perbedaan SKU dengan total quantity sama tetap ditampilkan, termasuk kode tambahan berjumlah nol (uji sintetis SO/DO).
- INV dan outlet khusus DMS3 dilewati. Gunakan template dengan Wrap Text pada W. Tinggi baris diperbesar jika perlu, hingga batas Excel. Untuk narasi panjang gunakan pratinjau lengkap di aplikasi. Pemeriksaan angka, periode dan kelengkapan data merupakan pengaman tambahan. Tidak ada inferensi penyebab transaksi.

## Pengujian
Jalankan python -m unittest -v dalam virtual environment. Untuk uji integrasi, letakkan dua workbook asli bernama finding(1).xlsx dan finding 2(2).xlsx di folder samples.
