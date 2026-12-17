# Modul pembagian JP + ATP, PROTA, PROSEM

Syarat: file xlsx HE tiap semester yang ada (dari tahap HE di chat ini, atau lampiran guru). Field `he` di spec boleh berisi path .xlsx HE atau .json.

## 1. Bahan dari guru
- Bab per semester: judul + subbab (A, B, C). Dari foto: tulis ulang hasil baca, minta guru konfirmasi dulu.
- TP per bab. Guru tidak punya: susun 2-4 TP per bab dari CP + subbab, kata kerja operasional (mengenal, menyebutkan, menjelaskan, membedakan, mempraktikkan). Tandai usulan, minta guru cek.
- ATP = urutan TP. Default sama dengan TP. Di dokumen: "Murid mampu: 1. ... 2. ...".
- CP + elemen, tiga pilihan untuk guru:
  1. guru kirim CP (ketik, salin, foto). Paling aman.
  2. pakai `data/cp/` bila mapel + fase ada.
  3. Claude tulis dari pengetahuan CP Kurikulum Merdeka terbaru, beri catatan "mohon dicocokkan dengan dokumen CP resmi".
- Opsional: guru kunci jumlah pertemuan bab tertentu, atau minta cadangan/review.

## 2. spec.json
```json
{
  "sekolah": "sdit1", "mapel": "Pendidikan Pancasila", "kelas": "1A", "fase": "A",
  "guru": "", "niy_guru": "",
  "tanggal_ttd": {"ganjil": "6 Juli 2026", "genap": "4 Januari 2027"},
  "cp": "Pada akhir fase A, murid …",
  "elemen": [{"nama": "Pancasila", "deskripsi": "Murid mampu …"}],
  "he": {"ganjil": "HE_PP_1A_Ganjil.xlsx", "genap": null},
  "cadangan": {"ganjil": 0, "genap": 0},
  "jp_sumatif": 2,
  "bab": [
    {"semester": "ganjil", "judul": "Aku dan Teman-temanku",
     "subbab": ["Diriku", "Teman-temanku", "Aturan Bermain Bersama Teman"],
     "tp": ["Mengenal diri sendiri", "…"], "atp": null, "bobot": null, "pertemuan": null}
  ],
  "dokumen": ["atp", "prota", "prosem"]
}
```
- `he.genap: null` bila HE genap belum ada. Bab genap tetap ditulis, JP jadi "… JP".
- `pertemuan`: angka hanya bila guru mengunci.
- `bobot`: default jumlah TP. Isi angka bila bab perlu lebih panjang.
- `cadangan`: pertemuan untuk review, muncul di Prota.
- `tanggal_ttd`: default kebiasaan sekolah, ganjil "6 Juli 2026", genap "4 Januari 2027". Ikuti tanggal guru bila disebut.
- `dokumen`: hanya yang diminta.

## 3. Jalankan
```
python3 scripts/perangkat.py --spec spec.json --outdir hasil/
```
Output: `ATP_….docx`, `PROTA_….docx`, `PROSEM_….xlsx` (hanya semester ber-HE), `pembagian_….json` (internal, untuk RPM di chat ini; jangan dikirim ke guru). PROSEM menyimpan data tersembunyi (kunci `pembagian`, `spec`, `he_ganjil`/`he_genap`), jadi di chat baru cukup file PROSEM.
`PERTEMUAN_KURANG` = bab lebih banyak dari pertemuan efektif. Bilang ke guru; tawarkan gabung bab atau kurangi pertemuan terkunci.

## 4. Cara bagi (sudah di script; jelaskan bila ditanya)
- Pertemuan HE dibagi ke bab berurutan, sebanding bobot (default jumlah TP), minimal 1 per bab.
- JP bab = jumlah JP pertemuannya (ikut JP per hari di roster).
- STS dan SAS/PAT: 2 JP / 1 pertemuan di Prota (format sekolah). STS ditaruh setelah bab yang berjalan saat STS.
- Prosem: pekan 1-5 tiap bulan dicentang sesuai tanggal pertemuan bab.

## 5. Serahkan
Kirim 3 file (ATP, PROTA, PROSEM). Tabel: bab, pertemuan, JP, rentang tanggal. Tawarkan RPM Bab 1. Sebut: "Kalau lanjut di chat baru, cukup lampirkan file PROSEM."
