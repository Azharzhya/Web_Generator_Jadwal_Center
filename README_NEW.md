# Generator Gambar Jadwal Center

Membuat gambar jadwal center (PNG, satu per staf per hari) dari Excel, lalu mengunduhnya dalam ZIP.
Excel diproses di browser dan tidak dikirim ke server. Perlu internet untuk memuat pustaka (SheetJS, JSZip) dan font.

## Kolom Excel
Hari / MEETING DAY, Staf / Officer / Petugas, Kode Center / Center ID, Jam / TIME, Desa, Total Member / Anggota.

## Aturan jam
Jam di Excel jadi patokan. Jika ada center yang tidak cocok (bentrok, di luar slot, jam kosong), unduhan ditahan sampai diperbaiki.

## Pasang di GitHub Pages
1. Unggah index.html, style.css, script.js, dan README.md ke bagian utama (root) repository.
2. Buka Settings > Pages, pilih Deploy from a branch, lalu branch main dan folder / (root).
3. Tunggu beberapa menit; alamatnya https://NAMA-AKUN.github.io/NAMA-REPO/

Jangan unggah file Excel berisi data center atau anggota ke repository publik.
