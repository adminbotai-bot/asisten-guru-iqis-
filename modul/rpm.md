# Modul RPM + LKM, asesmen, soal

1 RPM = 1 bab. Pendekatan Pembelajaran Mendalam (mindful, meaningful, joyful). Template `template/<sekolah>/rpm.docx`.

## 1. Bahan
- `pembagian_….json`: jumlah pertemuan, tanggal, JP bab. Belum ada: jalankan HE + perangkat dulu.
- Dari guru: buku (penerbit), sarana kelas (proyektor, IFP, alat peraga), kondisi murid bila mau (pengetahuan awal, minat). Tidak dijawab: isi dugaan wajar untuk kelas itu.
- 1 pertemuan = JP x 35 menit. 2 JP = 70 menit: Awal 10, Inti 50, Penutup 10. JP lain: sesuaikan.

## 2. rpm_isi.json
```json
{
  "sekolah": "sdit1", "mapel_singkat": "IPAS", "fase": "B", "kelas": "4C",
  "tahun_pelajaran": "2026/2027", "guru": "", "niy_guru": "", "tanggal_ttd": "13 Juli 2026",
  "blok": [ … ]
}
```
`mapel_singkat` muncul di cover + judul ("IPAS", "PENDIDIKAN PANCASILA", "MATEMATIKA").

### Tipe blok
| tipe | field | tampil |
|---|---|---|
| `bagian_utama` | `teks` | baris hijau (INFORMASI UMUM) |
| `bagian` | `teks` | baris merah (A. IDENTITAS MODUL) |
| `paragraf` | `teks` | paragraf |
| `daftar` | `butir` | nomor 1, 2, 3 |
| `poin` | `butir` | strip |
| `poin_tebal` | `butir` | bulat; format `**Label:** isi` |
| `tabel` | `header`, `baris` | 2-5 kolom. `kv: true` = label-isi tanpa header. `baris_kosong: 30` = daftar nilai. `pengantar` = kalimat di atas tabel |
| `pertemuan` | `teks` | judul pertemuan |
| `kegiatan` | `judul`, `isi` | langkah bernomor. `{"label": "Mindful Learning (10 menit):"}` = subjudul tanpa nomor. `{"catatan": "**Kelompok Mahir** …"}` = diferensiasi |
| `subjudul_poin` | `teks` | subjudul tebal berpoin |
| `subjudul` | `teks` | subjudul tebal |
| `teks` | `baris` | teks bebas (LKM, soal). `### Judul` = judul LKM. `**…**` satu baris = tebal |

Sel tabel boleh list string (beberapa baris). `**tebal**` boleh di semua teks.

### Kerangka (urut)
1. `bagian_utama` INFORMASI UMUM
2. `bagian` A. IDENTITAS MODUL: `tabel kv` Nama Penyusun, Satuan Pendidikan, Tahun Ajaran, Mata Pelajaran (lengkap), Jenjang/Kelas/Fase ("SD / 4 / B"), Bab/Topik Spesifik, Alokasi Waktu ("6 JP (3 pertemuan, 2 JP × 35 menit)"). Label `**…**`, nilai diawali ": ".
3. B. IDENTIFIKASI MURID: `tabel kv` Pengetahuan Awal, Minat Belajar, Kebutuhan Belajar
4. C. MATERI PELAJARAN: `paragraf` "Materi pembelajaran inti pada bab ini mencakup:" + `daftar`
5. D. DIMENSI PROFIL LULUSAN: `tabel` [Dimensi | Elemen yang Dikembangkan], 2-4 dari 8 dimensi (Keimanan dan Ketakwaan terhadap Tuhan YME, Kewargaan, Penalaran Kritis, Kreativitas, Kolaborasi, Kemandirian, Kesehatan, Komunikasi). Keimanan dan Ketakwaan selalu ada.
6. E. DESAIN PEMBELAJARAN: `tabel` [Komponen | Deskripsi]: Capaian Pembelajaran (CP) Fase X; Lintas Disiplin Ilmu; Tujuan Pembelajaran Bab N (list "Murid mampu …"); Praktik Pedagogis (Pendekatan *Deep Learning*) berisi Model, Metode, Mindful, Meaningful, Joyful; Pemanfaatan Digital; Sarana dan Prasarana
7. F. PENGALAMAN BELAJAR (RINCIAN PER PERTEMUAN), tiap pertemuan:
   - `pertemuan` "Pertemuan 1 (Selasa, 21 Juli 2026): Judul (TP 1 dan TP 2)", tanggal dari pembagian
   - `kegiatan` "Kegiatan Awal (10 menit):" salam, ketua kelas pimpin doa belajar, presensi; apersepsi (kaitkan pengalaman murid/pertemuan lalu, boleh nuansa Islam); pertanyaan pemantik; sampaikan tujuan
   - `kegiatan` "Kegiatan Inti (50 menit):" label Mindful Learning, Meaningful Learning, Joyful Learning + menit (total = waktu inti). Diferensiasi `catatan` Kelompok Mahir/Standar/Butuh Bimbingan minimal di satu pertemuan. Pertemuan pertama: asesmen diagnostik. Pertemuan terakhir: label Asesmen Sumatif.
   - `kegiatan` "Kegiatan Penutup (10 menit):" simpulkan bersama, umpan balik, refleksi, info pertemuan berikut, doa kafaratul majelis, salam
8. G. LKM (Lembar Kerja Murid): `teks`, satu LKM per aktivitas, `### LKM n: … (Pertemuan n)`, perintah jelas, isian titik-titik/tabel sederhana
9. H. ASESMEN: `tabel` [Jenis Asesmen | Teknik dan Instrumen] (Diagnostik, Formatif, Sumatif); `subjudul_poin` Rubrik Penilaian; per aspek `subjudul` "1. …" + `tabel` [Level | Deskripsi Kriteria yang Dapat Diamati], level Perlu Bimbingan, Cukup, Baik, Sangat Baik. Lalu daftar nilai, masing-masing `baris_kosong: 30`: Diagnostik [No, Nama Murid, Kesiapan Belajar (Non-Kognitif), Hasil Diagnostik Kognitif, Kelompok Awal]; Formatif [No, Nama Murid, P1, P2, …] maks 5 kolom (gabung bila pertemuan banyak); Sumatif [No, Nama Murid, Skor, Level Capaian]
10. I. PENGAYAAN DAN REMEDIAL: `poin_tebal` (`**Pengayaan:** …`, `**Remedial:** …`)
11. J. REFLEKSI DIRI MURID DAN GURU: `subjudul` Refleksi Diri Murid + `poin`; `subjudul` Refleksi Diri Guru + `poin`
12. K. LAMPIRAN: Lampiran 1 Daftar Media Pembelajaran (`tabel` [P | Media | Keterangan | Sumber], pengantar "Guru menonton video terlebih dahulu …"); berikutnya lembar asesmen diagnostik (+ kunci + aturan kelompok), kartu/permainan, kerangka laporan bila ada, Soal Tes Sumatif + Kunci Jawaban

### Kualitas
- Langkah konkret, siap dipraktikkan: siapa, berbuat apa, pakai benda apa, berapa menit. Larang kalimat umum seperti "guru menjelaskan materi".
- Tiap TP muncul minimal di satu pertemuan; pertemuan sebut TP-nya.
- Permainan Joyful punya nama + aturan jelas.
- Pakai "murid" (bukan siswa / peserta didik).
- Link video: jangan tulis link yang tidak diverifikasi. Kolom Sumber berisi kata kunci pencarian ("YouTube: cari 'gaya dorong dan tarik kelas 4'") + ingatkan guru menonton dulu. Link dari guru boleh.
- Soal sumatif default: 10 PG (a-d) + 5 isian singkat + kunci. Ikuti jumlah dari guru bila ada.

## 3. Jalankan
```
python3 scripts/rpm.py --isi rpm_isi.json --out "RPM_IPAS_4C_BAB_2.docx"
```
JSON rapi, UTF-8. Gagal karena JSON: perbaiki, jalankan ulang.

## 4. Serahkan
Kirim RPM. Ringkas 3-5 baris: pertemuan + tanggal, kegiatan/permainan utama, jenis asesmen. Minta guru cek alat-bahan, link video, nama/NIY.

## Dokumen lepas (soal, kisi-kisi, LKM, rubrik)
`rpm.py` dengan tambahan:
```json
"tanpa_cover": true,
"judul": ["SOAL SUMATIF BAB 2 IPAS", "FASE B / KELAS 4C"]
```
Isi blok yang perlu saja. Contoh soal: `bagian` "A. KISI-KISI" + `tabel` [No | TP | Indikator Soal | Level Kognitif | No. Soal]; `bagian` "B. SOAL" + `teks`; `bagian` "C. KUNCI JAWABAN DAN PEDOMAN PENSKORAN" + `tabel`.
