# Lapak Mobil Bekas

Website penawaran mobil bekas untuk wilayah Jabodetabek.

## Dashboard lead Google Sheets

Website dapat tetap memakai alur WhatsApp saja atau menyimpan penawaran ke Google Spreadsheet privat sebelum membuka WhatsApp.

1. Buat project Google Apps Script di [script.google.com](https://script.google.com/).
2. Salin isi `apps-script/Code.gs` ke project tersebut lalu simpan.
3. Jalankan `setup()` satu kali dan izinkan akses Google Sheets. Script membuat spreadsheet privat berisi ringkasan Dashboard dan sheet Leads dengan pilihan status.
4. Deploy Apps Script sebagai Web app. Atur **Execute as** ke akun Anda dan **Who has access** ke **Anyone** agar formulir publik dapat mengirim data. Endpoint publik hanya menerima penawaran baru; isinya tidak menyediakan akses untuk membaca spreadsheet.
5. Salin URL Web app hasil deployment ke konstanta `leadEndpoint` di `index.html`. Biarkan nilainya kosong untuk memakai alur WhatsApp saja.
6. Jaga spreadsheet tetap privat. Perbarui deployment Web app setiap kali mengubah kode Apps Script.

Setelah data tersimpan, halaman konfirmasi menampilkan nomor referensi dan tombol untuk melanjutkan ke WhatsApp. Formulir publik memakai honeypot dan validasi; pantau spreadsheet untuk kemungkinan spam.

## Halaman pencarian lokal

Halaman Jabodetabek tersedia di `/jual-mobil-bekas-jabodetabek/` dan tercantum di `sitemap.xml`. Tambahkan sitemap ke Google Search Console untuk meminta crawling; keputusan pengindeksan tetap ditentukan mesin pencari.
