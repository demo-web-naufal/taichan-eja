# Sate Taichan Eja

## Setup backend
1. Buat Google Sheet baru, buka Extensions > Apps Script, tempel `Code.gs`.
2. Jalankan fungsi `setup` sekali dan setujui izinnya.
3. Di Project Settings > Script Properties isi `TELEGRAM_TOKEN` (dari @BotFather) dan `TELEGRAM_CHAT_ID`. Untuk mendapat Chat ID: kirim pesan ke bot, lalu buka `https://api.telegram.org/bot<TOKEN>/getUpdates`.
4. Deploy > New deployment > Web app. Execute as: Me. Access: Anyone. Salin URL `/exec`.
5. Setelah mengubah kode, buat versi baru lewat Manage deployments.

## Frontend
Isi `API_URL` di `index.html`, lalu unggah ke GitHub Pages atau hosting statis lain.

## Yang diisi owner
- `SETTINGS`: alamat outlet, WhatsApp (awali 62), ongkir, menit kedaluwarsa, store_open.
- `MENU`: contoh `M1 | C1 | Sate Taichan Original | 10 tusuk | 25000 | (URL https) | TRUE | TRUE | 1`. C1 = Sate, C2 = Minuman.
- `CATEGORIES` sesuai kebutuhan.
- `setting-dashboard`: gambar dan teks tampilan. Kolom `bagian` (logo, hero, promo, chatbot, menu), `id` (untuk menu isi menu_id yang sama dengan sheet MENU), `judul`, `teks`, `link_gambar` (URL https dari ImageKit), `aktif` (TRUE/FALSE). Tambah promo dengan menambah baris. Muat ulang halaman setelah mengedit.

## Alur
Menu > keranjang > data dan cara terima > ringkasan > pesanan tersimpan > QRIS simulasi > owner mengubah `payment_status` / `order_status` di sheet ORDERS (satu sel per kali) > Telegram terkirim.

## AI
Saat ini rule-based (`answer()` di `index.html`). AI API nantinya dipanggil dari Apps Script, key disimpan di Script Properties.

## Daftar uji (belum dijalankan)
- [ ] Tambah, ubah, hapus item
- [ ] Checkout antar owner, Gojek, ambil di lokasi
- [ ] Alamat kosong ditolak
- [ ] Data masuk ke ORDERS dan ORDER_ITEMS
- [ ] Telegram menerima pesanan dan perubahan status
- [ ] Token Telegram salah: pesanan tetap tersimpan, dikirim ulang setelah diperbaiki
- [ ] Klik ganda tidak membuat pesanan dobel
- [ ] Tampilan HP dan desktop
