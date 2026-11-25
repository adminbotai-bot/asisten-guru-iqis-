#!/usr/bin/env python3
"""Generator Hari Efektif (HE) per mapel - Asisten Guru SDIT Ibnul Qayyim.

Contoh:
  python3 hari_efektif.py --sekolah sdit1 --semester ganjil --mapel IPAS \
      --kelas 5A --hari selasa --guru "Nama Guru" --out HE_IPAS_5A.xlsx

--hari boleh lebih dari satu: --hari selasa,kamis
Mencetak ringkasan JSON ke stdout.
"""
import argparse, json, os, sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HARI = {"senin": 0, "selasa": 1, "rabu": 2, "kamis": 3, "jumat": 4, "jum'at": 4}
NAMA_HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Ahad"]
SINGKAT = ["Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Ahd"]
BULAN = ["", "JAN", "FEB", "MRT", "APR", "MEI", "JUN", "JUL", "AGU", "SEP", "OKT", "NOV", "DES"]
BULAN_PANJANG = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
                 "Agustus", "September", "Oktober", "November", "Desember"]

WARNA = {
    "sabtu": "FFD966", "ahad": "FF0000", "libur": "EA4335",
    "mpls": "4CAF50", "ujian": "A4C2F4", "tidak_efektif": "D9D2E9",
    "kegiatan_efektif": "F9BC05", "pertemuan": "C6EFCE",
}


def tgl(s):
    return dt.date.fromisoformat(s)


def fmt_tgl(a, b):
    if a == b:
        return f"{a.day} {BULAN_PANJANG[a.month]} {a.year}"
    if a.month == b.month:
        return f"{a.day}–{b.day} {BULAN_PANJANG[a.month]} {a.year}"
    return f"{a.day} {BULAN_PANJANG[a.month]} – {b.day} {BULAN_PANJANG[b.month]} {b.year}"


def muat_kaldik(path, semester):
    data = json.load(open(path, encoding="utf-8"))
    sem = data["semester"].get(semester)
    if not sem or sem.get("belum_tersedia"):
        sys.exit(f"KALDIK_BELUM_ADA: kaldik semester {semester} belum dimasukkan ke skill.")
    status = {}
    for a in sem["agenda"]:
        d, end = tgl(a["dari"]), tgl(a["sampai"])
        while d <= end:
            if d.weekday() < 5:  # Sabtu/Ahad sudah otomatis libur
                status[d] = (a["status"], a["ket"])
            d += dt.timedelta(days=1)
    return data, sem, status


def kategori(d, status):
    if d.weekday() == 5:
        return "sabtu", "Sabtu"
    if d.weekday() == 6:
        return "ahad", "Ahad"
    if d in status:
        st, ket = status[d]
        if st == "tidak_efektif":
            k = ket.lower()
            if "mpls" in k:
                return "mpls", ket
            if "ujian" in k or "sts" in k or "sas" in k:
                return "ujian", ket
        return st, ket
    return "efektif", ""


def hitung(sem, status, hari_mapel):
    mulai, selesai = tgl(sem["mulai"]), tgl(sem["selesai"])
    bulan_list, d = [], dt.date(mulai.year, mulai.month, 1)
    while d <= selesai:
        bulan_list.append((d.year, d.month))
        d = dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    hasil, nomor = [], 0
    for (y, m) in bulan_list:
        first = dt.date(y, m, 1)
        nxt = dt.date(y + (m == 12), m % 12 + 1, 1)
        hari = [first + dt.timedelta(i) for i in range((nxt - first).days)]
        hl = hbte_sekolah = 0
        pertemuan = []
        pekan_kalender, pekan_efektif = set(), set()
        for h in hari:
            kat, _ = kategori(h, status)
            senin = h - dt.timedelta(h.weekday())
            if h.weekday() < 5:
                pekan_kalender.add(senin)
            if kat in ("sabtu", "ahad", "libur"):
                hl += 1
            elif kat in ("efektif", "kegiatan_efektif"):
                pekan_efektif.add(senin)
                if h.weekday() in hari_mapel:
                    nomor += 1
                    pertemuan.append((h, nomor))
            else:
                hbte_sekolah += 1
        urut_pekan = sorted(pekan_kalender)
        pekan_ke = {h: urut_pekan.index(h - dt.timedelta(h.weekday())) + 1
                    for h, _ in pertemuan}
        hasil.append({
            "tahun": y, "bulan": m, "hari": hari, "pekan_ke": pekan_ke,
            "PK": len(pekan_kalender), "PE": len(pekan_efektif),
            "HK": len(hari), "HL": hl,
            "HE_sekolah": len(hari) - hl - hbte_sekolah,
            "pertemuan": pertemuan,
        })
    return hasil


def tulis_xlsx(out, sekolah, semester, tp, mapel, kelas, hari_mapel, guru, hasil, sem, status):
    wb = Workbook()
    ws = wb.active
    ws.title = f"HE {semester.upper()}"[:31]
    ws.sheet_view.showGridLines = False
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    bold = Font(bold=True)
    fill = lambda c: PatternFill("solid", fgColor=c)

    ncol_hari = 37
    c_first = 4                       # kolom D
    c_stat = c_first + ncol_hari      # kolom AO
    last = c_stat + 6                 # kolom AU

    judul = ["KALENDER HARI EFEKTIF", sekolah["nama"], f"SEMESTER {semester.upper()}",
             f"TAHUN PELAJARAN {tp.replace('/', '-')}",
             f"Mata Pelajaran: {mapel}   |   Kelas: {kelas}   |   Hari: "
             + ", ".join(NAMA_HARI[h] for h in sorted(hari_mapel))]
    for i, t in enumerate(judul, start=2):
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=last)
        c = ws.cell(i, 2, t)
        c.font = Font(bold=True, size=14 if i < 6 else 11)
        c.alignment = center

    r = 8
    ws.merge_cells(start_row=r, start_column=c_stat, end_row=r, end_column=c_stat + 1)
    ws.cell(r, c_stat, "Pekan").alignment = center
    ws.merge_cells(start_row=r, start_column=c_stat + 2, end_row=r, end_column=last)
    ws.cell(r, c_stat + 2, "Jumlah Hari").alignment = center
    r = 9
    head = ["Tahun/ Semester", "Bulan"] + [SINGKAT[i % 7] for i in range(ncol_hari)] + \
           ["PK", "PE", "HK", "HL", "HBTE", "HE", "HE Smt"]
    for j, h in enumerate(head, start=2):
        c = ws.cell(r, j, h)
        c.font = bold
        c.alignment = center
        c.border = border
        c.fill = fill("D9D9D9")

    r = 10
    awal = r
    for idx, b in enumerate(hasil):
        y, m = b["tahun"], b["bulan"]
        ws.cell(r, 2, str(y) if idx == 0 or m == 1 else ("Gasal" if idx == 1 and semester == "ganjil"
                                                          else ("Genap" if idx == 1 else ""))).alignment = center
        ws.cell(r, 3, BULAN[m]).font = bold
        ws.cell(r, 3).alignment = center
        offset = dt.date(y, m, 1).weekday()
        nomor_di = {h: n for h, n in b["pertemuan"]}
        for h in b["hari"]:
            col = c_first + offset + h.day - 1
            c = ws.cell(r, col, h.day)
            c.alignment = center
            c.border = border
            kat, _ = kategori(h, status)
            if kat in WARNA:
                c.fill = fill(WARNA[kat])
                if kat in ("ahad", "libur"):
                    c.font = Font(color="FFFFFF", bold=True)
            if h in nomor_di:
                n = ws.cell(r + 1, col, nomor_di[h])
                n.alignment = center
                n.font = Font(bold=True, color="006100")
                n.fill = fill(WARNA["pertemuan"])
                n.border = border
        for j in range(c_first, c_stat):
            ws.cell(r, j).border = border
        L = get_column_letter
        vals = [b["PK"], b["PE"], b["HK"], b["HL"],
                f"={L(c_stat+2)}{r}-{L(c_stat+3)}{r}-{L(c_stat+5)}{r}", len(b["pertemuan"])]
        for k, v in enumerate(vals):
            c = ws.cell(r, c_stat + k, v)
            c.alignment = center
            c.border = border
        r += 2
    akhir = r - 2
    L = get_column_letter
    ws.merge_cells(start_row=awal, start_column=last, end_row=akhir + 1, end_column=last)
    c = ws.cell(awal, last, f"=SUM({L(c_stat+5)}{awal}:{L(c_stat+5)}{akhir})")
    c.font = Font(bold=True, size=14)
    c.alignment = center
    c.border = border
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=c_stat - 1)
    ws.cell(r, 2, "JUMLAH").font = bold
    ws.cell(r, 2).alignment = center
    for k in range(6):
        col = c_stat + k
        c = ws.cell(r, col, f"=SUM({L(col)}{awal}:{L(col)}{akhir+1})")
        c.font = bold
        c.alignment = center
        c.border = border

    # Legenda
    r += 2
    ws.cell(r, 2, "LEGENDA:").font = bold
    leg = [("pertemuan", "Pertemuan ke-n (baris hijau di bawah tanggal)"), ("libur", "Libur"),
           ("sabtu", "Sabtu (libur, 5 hari sekolah)"), ("ahad", "Ahad"), ("mpls", "MPLS"),
           ("ujian", "Ujian STS/SAS"), ("tidak_efektif", "Tidak efektif (kegiatan/pasca-SAS)"),
           ("kegiatan_efektif", "Kegiatan/upacara (KBM tetap dihitung)")]
    for i, (k, t) in enumerate(leg):
        rr = r + 1 + i
        ws.cell(rr, 2).fill = fill(WARNA[k])
        ws.cell(rr, 2).border = border
        ws.cell(rr, 3, t)
    ws.cell(r + 1, 22, "PK = Pekan Kalender, PE = Pekan Efektif, HK = Hari Kalender,")
    ws.cell(r + 2, 22, "HL = Hari Libur, HBTE = Hari Belajar Tidak Efektif, HE = Jumlah Pertemuan")

    # Keterangan agenda
    r += len(leg) + 3
    ws.cell(r, 2, f"KETERANGAN SEMESTER {semester.upper()}:").font = bold
    r += 1
    for a in sem["agenda"]:
        ws.cell(r, 2, fmt_tgl(tgl(a["dari"]), tgl(a["sampai"])))
        ws.cell(r, 8, a["ket"])
        r += 1

    # Tanda tangan
    r += 1
    ws.cell(r, 30, f"{sekolah['kota']}, ........................")
    ws.cell(r + 1, 4, "Mengetahui,")
    ws.cell(r + 2, 4, "Kepala Sekolah")
    ws.cell(r + 2, 30, f"Guru Mata Pelajaran {mapel}")
    ws.cell(r + 6, 4, sekolah["kepala_sekolah"]).font = Font(bold=True, underline="single")
    ws.cell(r + 6, 30, guru or "...................................").font = Font(bold=True, underline="single")

    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 7
    for j in range(c_first, c_stat):
        ws.column_dimensions[L(j)].width = 4.8
    for j in range(c_stat, last + 1):
        ws.column_dimensions[L(j)].width = 6.5
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--sekolah", default="sdit1", choices=["sdit1", "sdit2"])
    p.add_argument("--semester", required=True, choices=["ganjil", "genap"])
    p.add_argument("--mapel", required=True)
    p.add_argument("--kelas", required=True)
    p.add_argument("--hari", required=True, help="mis. selasa atau selasa,kamis")
    p.add_argument("--guru", default="")
    p.add_argument("--jp", default="2", help="JP per pertemuan: 2  atau  selasa=2,kamis=3")
    p.add_argument("--json", default="", help="simpan data pertemuan (untuk ATP/Prota/Prosem)")
    p.add_argument("--kaldik", default=os.path.join(BASE, "data", "kaldik_2026_2027.json"))
    p.add_argument("--out", required=True)
    a = p.parse_args()

    hari_mapel = set()
    for h in a.hari.lower().replace(" ", "").split(","):
        if h not in HARI:
            sys.exit(f"Hari tidak dikenal: {h}. Pakai senin/selasa/rabu/kamis/jumat.")
        hari_mapel.add(HARI[h])
    jp_hari = {}
    for part in a.jp.lower().replace(" ", "").split(","):
        if not part:
            continue
        try:
            if "=" in part:
                k, v = part.split("=", 1)
                if k not in HARI:
                    sys.exit(f"JP_SALAH: hari '{k}' tidak dikenal. Contoh: --jp selasa=2,kamis=3")
                jp_hari[HARI[k]] = int(v)
            else:
                jp_hari = {h: int(part) for h in hari_mapel}
        except ValueError:
            sys.exit(f"JP_SALAH: '{part}' bukan angka. Contoh: --jp 2  atau  --jp selasa=2,kamis=3")
    for h in hari_mapel:
        jp_hari.setdefault(h, 2)
    sekolah = json.load(open(os.path.join(BASE, "data", "sekolah.json"), encoding="utf-8"))[a.sekolah]
    pv = os.path.join(BASE, "data", "sekolah_privat.json")
    if os.path.exists(pv):
        sekolah.update(json.load(open(pv, encoding="utf-8")).get(a.sekolah, {}))
    if not sekolah.get("kepala_sekolah"):
        sekolah["kepala_sekolah"] = "......................................"
    data, sem, status = muat_kaldik(a.kaldik, a.semester)
    hasil = hitung(sem, status, hari_mapel)
    for path in (a.out, a.json):
        if path and os.path.dirname(path):
            os.makedirs(os.path.dirname(path), exist_ok=True)
    def mulai_agenda(kata):
        for ag in sem["agenda"]:
            if kata in ag["ket"].upper():
                return ag["dari"]
        return None
    tulis_xlsx(a.out, sekolah, a.semester, data["tahun_pelajaran"], a.mapel, a.kelas,
               hari_mapel, a.guru, hasil, sem, status)

    ringkas = {
        "file": a.out, "sekolah": sekolah["nama"], "mapel": a.mapel, "kelas": a.kelas,
        "hari": [NAMA_HARI[h] for h in sorted(hari_mapel)],
        "total_pertemuan": sum(len(b["pertemuan"]) for b in hasil),
        "per_bulan": [], "tidak_dihitung": [],
    }
    for b in hasil:
        ringkas["per_bulan"].append({
            "bulan": f"{BULAN_PANJANG[b['bulan']]} {b['tahun']}",
            "pertemuan": len(b["pertemuan"]),
            "tanggal": [h.day for h, _ in b["pertemuan"]],
        })
        for h in b["hari"]:
            kat, ket = kategori(h, status)
            if h.weekday() in hari_mapel and kat not in ("efektif", "kegiatan_efektif"):
                ringkas["tidak_dihitung"].append(f"{h.day} {BULAN_PANJANG[h.month]}: {ket}")
    ringkas["jp_per_hari"] = {NAMA_HARI[h]: jp_hari[h] for h in sorted(hari_mapel)}
    ringkas["total_jp"] = sum(jp_hari[h.weekday()] for b in hasil for h, _ in b["pertemuan"])
    if a.json:
        data_he = {
            "sekolah_id": a.sekolah, "semester": a.semester, "tahun_pelajaran": data["tahun_pelajaran"],
            "mapel": a.mapel, "kelas": a.kelas, "guru": a.guru,
            "hari": ringkas["hari"], "jp_per_hari": ringkas["jp_per_hari"],
            "total_pertemuan": ringkas["total_pertemuan"], "total_jp": ringkas["total_jp"],
            "sts_mulai": mulai_agenda("STS"), "sas_mulai": mulai_agenda("SAS"),
            "bulan": [{"tahun": b["tahun"], "bulan": b["bulan"],
                       "nama": BULAN_PANJANG[b["bulan"]]} for b in hasil],
            "pertemuan": [{"ke": n, "tanggal": h.isoformat(), "hari": NAMA_HARI[h.weekday()],
                           "bulan": h.month, "tahun": h.year, "pekan_ke": b["pekan_ke"][h],
                           "jp": jp_hari[h.weekday()]}
                          for b in hasil for h, n in b["pertemuan"]],
        }
        json.dump(data_he, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        ringkas["file_json"] = a.json
    print(json.dumps(ringkas, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
