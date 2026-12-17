# Modul HE

Output: xlsx HE. Data pertemuan ikut tersimpan di sheet tersembunyi `_data` (kunci `he`) untuk tahap berikutnya dan untuk chat lain.
Format HE = salinan kaldik sekolah (`template/<sekolah>/he.xlsx`: SDIT 1 hijau, SDIT 02 merah) + satu baris di bawah tiap bulan berisi nomor pertemuan di tanggal hari mapel. Warna tanggal, daftar keterangan, dan tanda tangan kepsek mengikuti kaldik.

## JP: per pertemuan, bukan per minggu
HE menghitung PERTEMUAN. Total JP = jumlah JP tiap pertemuan (13 pertemuan x 2 JP = 26 JP).
Guru sering menyebut JP mingguan ("MTK 4 JP"). Selalu pastikan dua hal:
1. total JP per minggu dari roster, dan
2. hari pertemuan + JP tiap hari.
Contoh: 4 JP/minggu, Senin & Rabu = 2 JP per pertemuan (bukan 4). Angka tunggal tanpa keterangan: tanyakan "per minggu atau per pertemuan?".
Jalankan dengan `--jp-minggu` supaya script mengecek: jumlah JP per pertemuan dalam seminggu harus sama dengan JP mingguan. Pembagian tidak rata (mis. 5 JP dalam 2 pertemuan): tanya JP tiap hari.

## Jalankan
```
python3 scripts/hari_efektif.py --sekolah sdit1 --semester ganjil \
  --mapel "IPAS" --kelas "5A" --hari selasa,kamis --jp selasa=2,kamis=3 --jp-minggu 5 \
  --guru "Nama Guru, S.Pd" \
  --out "HE_IPAS_5A_Ganjil.xlsx"
```
- `--hari`: senin/selasa/rabu/kamis/jumat, pisah koma.
- `--jp`: JP PER PERTEMUAN, satu angka (`--jp 2`) atau per hari (`--jp selasa=2,kamis=3`).
- `--jp-minggu`: total JP per minggu dari roster. Bila hanya ini yang ada dan bisa dibagi rata, JP per pertemuan dihitung otomatis.
- Error `JP_TIDAK_COCOK` / `JP_TIDAK_RATA` / `JP_BELUM_ADA`: tanyakan ke guru, jangan menebak.
- Di ringkasan tulis: "x pertemuan x y JP = z JP" (atau rincian per hari) supaya guru bisa cek.
- Kirim hanya file xlsx ke guru. Tahap berikutnya membaca data langsung dari xlsx ini (`"he": {"ganjil": "HE_….xlsx"}` di spec). `--json` opsional, untuk keperluan internal saja, tidak dikirim ke guru.
- Dua semester: jalankan dua kali (`ganjil`, `genap`).

## Serahkan
1. file xlsx
2. tabel per bulan: jumlah pertemuan + tanggal
3. total pertemuan, total JP
4. hari mapel tidak dihitung + alasan (`tidak_dihitung`)
5. isi `catatan` bila ada (mis. kaldik genap belum memuat STS/PAT), sampaikan apa adanya
6. tawarkan lanjut ke pembagian JP untuk ATP, Prota, Prosem

## Aturan hitung (sudah di script)
- 5 hari sekolah. Sabtu, Ahad libur.
- Tidak dihitung: libur umum/yayasan/semester, MPLS, STS, SAS, pasca-SAS, outing, kegiatan yang meniadakan KBM.
- Tetap dihitung: status `kegiatan_efektif` (upacara dsb).
- Kolom: PK pekan kalender, PE pekan ada KBM, HK hari kalender, HL hari libur, HE hari efektif sekolah menurut kaldik (sama untuk semua mapel dan kelas), HBTE = HK - HL - HE (format sekolah). Jumlah pertemuan mapel terlihat dari nomor di bawah tanggal.

## Libur/kegiatan tambahan dari guru
Salin `data/kaldik_2026_2027.json` ke direktori kerja, tambah agenda (status `libur`, `tidak_efektif`, atau `kegiatan_efektif`), jalankan dengan `--kaldik <salinan>`. Sebut di ringkasan bahwa hasil memakai tambahan guru. Data asli skill jangan diubah.
