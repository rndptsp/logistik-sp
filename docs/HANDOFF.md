# Serah-terima pengembangan dashboard (untuk sesi Claude berikutnya)

Ringkasan konteks dari percakapan panjang Okt–Des 2026 dengan Rendy (Kepala Unit R&D / pemilik dashboard Outbound Logistics PT Semen Padang).
Jawab dalam **Bahasa Indonesia**, lugas, berbasis data, tutup dengan tantangan/tindak lanjut.

## Arsitektur
- SPA statis di Cloudflare Pages (`logistik-sp.pages.dev`): `index.html`, `app.js`, `style.css`. Data = `data/site.enc` (terenkripsi, kunci publik `tools/lock.json`) + `data/meta.json`.
- Data master (rilis, SO, target, gudang, kapal, kontrak) **hanya di R2**; diproses di GitHub Actions `build.yml`:
  `tools/master/run_web.py` → `update_target.py` / `update_master.py` / … → `tools/build_site_baru.py`.
- Upload: halaman `admin/` (slot rilis, so, tactical, snop, monitoring, gudang, kapal, kontrak) atau file tersegel `python3 tools/repo_inbox.py seal <slot> <file>` → `inbox_repo/*.enc` (commit+push; build membuka lalu menghapus).
- Picu build: `gh api -X POST repos/rndptsp/logistik-sp/actions/workflows/build.yml/dispatches -f ref=main` (GraphQL diblokir). Error build: anotasi check-run (`gh api repos/.../check-runs/<job>/annotations`).
- `tools/master/settings.json` di repo menang atas salinan R2 (alias plant, provinsi non-kinerja, target internal %).

## Aturan keamanan (wajib)
- Repo **publik**: jangan commit data master/xlsx/csv/alamat/koordinat/kontrak; hanya `site.enc`, `meta.json`, `inbox_repo/*.enc`.
- Log build hanya jumlah baris & jenis error, **tidak pernah angka data**.
- Jangan simpan password viewer/secret di repo, log, R2 atau file. Uji lokal pakai data sintetis `tools/dev/fake_store.py` + password uji `uji12345`.
- Password viewer pernah tertulis di chat (2 Des 2026) → **harus diganti** (`python tools/build_site_baru.py --password` di laptop).
- Commit diakhiri baris atribusi yang diminta harness.

## Konvensi tampilan (disepakati)
- Urutan kolom: Target FM | Realisasi | [Target MTD | Gap | % Ach.] | [SO | SO terkirim | Gap/SO open | % OF | % OF ops | % OF SDD (H+1)] | [LM | Gap vs LM | vs LM] | Trip/SLA. Warna grup: target krem, SO hijau, LM biru. `arrangeCols()` di app.js mengatur ini.
- Default filter market = **Retail (zak)**; market Curah = curah + jumbo + ZAK KHUSUS (DuPro+).
- Region: **NS** = Aceh, Sumatera Utara, Riau Kepulauan/Kepri; **CS** = Sumatera Barat, Riau Daratan, Jambi, Bengkulu; lainnya = Lainnya (Sumsel NON AP1). Tabel provinsi dikelompokkan per region + subtotal.
- Moda laut dirinci **Kontainer / Poly / Lasahan** (`modaGroups`, `F.sub`); poly = kata POLY di material atau FRC KAPAL; target FOB dibagi pakai porsi POLY di target brand (kolom Handling file target) atau, bila tak ada, porsi realisasi.
- SO (`B.som`): SO = dibuat bulan ini + open bulan lalu (berlaku 30 hari); terkirim = dimuat bulan ini atas SO itu; % OF = terkirim/SO; OF ops = terkirim/SO baru; SDD = terkirim s.d. Tgl SO+1 / SO.
- Kapal: timeline per dermaga, hijau lasahan / merah poly, tabel dikelompokkan per muatan; kontainer = blok sendiri per **distributor**, kapasitas 26 t/kontainer (Teluk Bayur 20 t), kontainer = ton/kapasitas (trip diabaikan). DC Bypass T Bayur dipetakan ke PP TELUK BAYUR.
- Halaman: Ringkasan (peta + region + Top 10 distrik / Top 5 lainnya, Best/Worst), Brand, Toko (`#/toko/<kode>`), Truk (`#/truk/<nopol>`, ikut filter periode), tombol **Cetak** = PNG 4K satu lembar (html2canvas lokal di `assets/vendor`).

## Target
- `update_target.py` mengenali file dari **isinya**: format lama (Tactical Sheet1, SNOP `Rincian`, Monitoring `Target Ekspeditur`) atau format baru Des 2026 (**Kirim Retail** sheet `TD` + **Target Transportir** Sheet1). Target Internal = SNOP × 115% zak darat / 100% zak laut / 105% curah.
- Target brand: `data/target_brand.csv.gz` (kolom POLY). Curah bulan dengan format baru diambil dari target brand SNOP tersimpan.

## Terbuka / tindak lanjut
1. Ganti password viewer (prioritas).
2. Konfirmasi: FRC dari PP Belawan → tetap per distributor (aturan lama) atau transportir "SBA".
3. Target curah Desember: cek di dashboard; bila kosong upload SNOP Desember (sheet Rincian).
4. Kapal: usulan kolom hari sandar / hari idle / t per hari sandar (ditahan user).
5. Data 2025 tidak ada di dashboard (mulai 1 Jan 2026); YoY perlu rekap 2025 dari user.
6. Lama: koordinat Ampalu Bengkulu Utara; label 128 t FRC vs FOT CONTAINER; target SMBR 4.000 t/bln tanpa realisasi.
