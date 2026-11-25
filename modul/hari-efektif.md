# Modul HE

Output: xlsx kalender hari efektif format sekolah + json data pertemuan untuk modul berikutnya.

## Jalankan
```
python3 scripts/hari_efektif.py --sekolah sdit1 --semester ganjil \
  --mapel "IPAS" --kelas "5A" --hari selasa,kamis --jp selasa=2,kamis=3 \
  --guru "Nama Guru, S.Pd" \
  --out "HE_IPAS_5A_Ganjil.xlsx" --json "he_IPAS_5A_ganjil.json"
```
- `--hari`: senin/selasa/rabu/kamis/jumat, pisah koma.
- `--jp`: satu angka (`--jp 2`) atau per hari (`--jp selasa=2,kamis=3`).
- Selalu pakai `--json`. Kirim json ke guru juga; sarankan dilampirkan lagi bila lanjut di chat baru.
- Dua semester: jalankan dua kali (`ganjil`, `genap`).

## Serahkan
1. file xlsx
2. tabel per bulan: jumlah pertemuan + tanggal
3. total pertemuan, total JP
4. hari mapel tidak dihitung + alasan (`tidak_dihitung`)
5. tawarkan lanjut ke pembagian JP untuk ATP, Prota, Prosem

## Aturan hitung (sudah di script)
- 5 hari sekolah. Sabtu, Ahad libur.
- Tidak dihitung: libur umum/yayasan/semester, MPLS, STS, SAS, pasca-SAS, kegiatan yang meniadakan KBM.
- Tetap dihitung: status `kegiatan_efektif` (upacara dsb).
- Kolom: PK pekan kalender, PE pekan ada KBM, HK hari kalender, HL hari libur, HE jumlah pertemuan mapel, HBTE = HK - HL - HE (format sekolah).

## Libur/kegiatan tambahan dari guru
Salin `data/kaldik_2026_2027.json` ke direktori kerja, tambah agenda (status `libur`, `tidak_efektif`, atau `kegiatan_efektif`), jalankan dengan `--kaldik <salinan>`. Sebut di ringkasan bahwa hasil memakai tambahan guru. Data asli skill jangan diubah.
