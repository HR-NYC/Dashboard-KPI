# Dashboard KPI (GitHub Pages + Google Apps Script + Google Sheet)

## Demo
Buka `index.html`. Username: debora, tarissa, cs, smc, gd, pd1, pd2, prd, qc. Password: username + 12345.

## Produksi
1. Google Sheet baru (bagikan hanya ke HR) > Extensions > Apps Script > tempel `Code.gs` > jalankan `setup`.
2. Tab `Karyawan`: isi email dan `password_baru` (min. 8 karakter, beda tiap orang) > jalankan `kunciPassword`.
3. Deploy > Web app: Execute as **Me**, access **Anyone**.
4. Isi `API_URL` (berakhiran /exec) di `index.html`, upload ke GitHub.
5. Setelah memperbarui `Code.gs`: jalankan `setup` lagi (menambah tab Evidence) dan deploy versi baru.
6. Reset password: isi `password_baru`, jalankan `kunciPassword` lagi.

Jangan commit data karyawan ke repo. Setiap ubah `Code.gs`, deploy versi baru.
