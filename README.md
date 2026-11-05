# FAIMS EMPIRE Printing

Laman cetakan online FAIMS EMPIRE: katalog 84 produk dengan harga ikut kuantiti, akaun pelanggan, troli, checkout, bayaran toyyibPay (FPX/kad) dan panel admin.

## Fail
- `index.html` - laman kedai (pelanggan)
- `admin.html` - panel admin (produk, harga, gambar, pesanan, pelanggan, tetapan)
- `config.js` - tetapan sambungan (API_URL Apps Script, nombor WhatsApp)
- `products.json` - katalog lalai untuk diimport ke dalam sistem
- `backend/Code.gs` - backend Google Apps Script (Google Sheet sebagai pangkalan data)
- `img/` - gambar produk sementara (SVG). Gambar sebenar dimuat naik melalui panel admin.

## Pasang backend (sekali sahaja, 10 minit)
1. Buka Google Drive > New > Google Sheets (namakan "FAIMS Printing DB").
2. Extensions > Apps Script. Padam kod sedia ada, tampal keseluruhan `backend/Code.gs`, Save.
3. Pilih fungsi `setup` di bar atas, tekan Run, benarkan kebenaran (Sheet dan Drive). Tab Produk, Pesanan, Pelanggan, Admin, Tetapan akan dicipta.
4. Deploy > New deployment > Select type: Web app > Execute as: Me > Who has access: Anyone > Deploy. Salin Web app URL.
5. Tampal URL itu ke dalam `config.js` (API_URL) dan commit ke GitHub.
6. Buka `admin.html` > log masuk (admin / FaimsEmpire2026) > Produk > "Import katalog lalai". Tukar kata laluan di Tetapan.

## Bayaran online (toyyibPay)
1. Daftar di toyyibpay.com (percuma, guna SSM FAIMS EMPIRE), cipta satu Category dan salin Category Code serta Secret Key.
2. Dalam admin > Tetapan: mod toyyibPay = Live (atau Sandbox untuk ujian), masukkan Category Code, Secret Key dan URL laman web. Simpan.
3. Pelanggan akan dibawa ke halaman bayaran toyyibPay; status pesanan bertukar ke "Dibayar" secara automatik selepas bayaran.

Selagi toyyibPay belum diaktifkan, pesanan tetap boleh dibuat dan pelanggan diminta hantar bukti bayaran melalui WhatsApp.

Direka & dibangunkan oleh FAIMS EMPIRE.
