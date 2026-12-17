#!/usr/bin/env python3
"""Generator Hari Efektif (HE) per mapel - Asisten Guru SDIT Ibnul Qayyim.

Contoh:
  python3 hari_efektif.py --sekolah sdit1 --semester ganjil --mapel IPAS \
      --kelas 5A --hari selasa --guru "Nama Guru" --out HE_IPAS_5A.xlsx

--hari boleh lebih dari satu: --hari selasa,kamis
Mencetak ringkasan JSON ke stdout.
"""
import argparse, json, os, sys, datetime as dt
import openpyxl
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


def muat_kaldik(path, semester, sid="sdit1"):
    data = json.load(open(path, encoding="utf-8"))
    sem = data["semester"].get(semester)
    if not sem or sem.get("belum_tersedia"):
        sys.exit(f"KALDIK_BELUM_ADA: kaldik semester {semester} belum dimasukkan ke skill.")
    status, warna = {}, {}
    agenda = list(sem["agenda"]) + list((sem.get("pengecualian") or {}).get(sid, []))
    for a in agenda:
        d, end = tgl(a["dari"]), tgl(a["sampai"])
        while d <= end:
            if d.weekday() < 5:  # Sabtu/Ahad sudah otomatis libur
                status[d] = (a["status"], a["ket"])
                if a.get("warna"):
                    warna[d] = a["warna"]
            elif a.get("akhir_pekan") and a.get("warna"):
                warna[d] = a["warna"]
            d += dt.timedelta(days=1)
    sem["_warna"] = warna
    sem["_warna_default"] = data.get("warna_default", {})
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


def warna_tanggal(d, status, sem):
    w = sem["_warna"].get(d)
    if w:
        return w
    kat, _ = kategori(d, status)
    dfl = sem["_warna_default"]
    if kat == "sabtu":
        return dfl.get("sabtu", "FFD966")
    if kat == "ahad":
        return dfl.get("ahad", "FF0000")
    if kat in ("libur", "tidak_efektif", "mpls", "ujian", "kegiatan_efektif"):
        return dfl.get({"mpls": "tidak_efektif", "ujian": "tidak_efektif"}.get(kat, kat))
    return None


def gelap(hexw):
    r, g, b = (int(hexw[i:i + 2], 16) for i in (0, 2, 4))
    return (0.299 * r + 0.587 * g + 0.114 * b) < 140


SINGKAT_BULAN = {"sdit1": ["", "JAN", "FEB", "MRT", "APR", "MEI", "JUN", "JUL", "AGU", "SEP", "OKT", "NOV", "DES"],
                 "sdit2": ["", "JAN", "FEB", "MRT", "APR", "MEI", "JUN", "JUL", "AGT", "SEP", "OKT", "NOV", "DES"]}


def tulis_xlsx_template(tpl, out, sid, sekolah, semester, tp, mapel, kelas, hasil, sem, status):
    """HE = salinan kaldik sekolah + satu baris tanda pertemuan di bawah tiap bulan."""
    from copy import copy as cp
    import re as _re
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    ws.title = (_re.sub(r"[\\/*?:\[\]]", " ", f"HE {mapel} {kelas}").strip())[:31] or "HE"
    maxc = max(ws.max_column, 48)
    gaya = lambda r: {c: cp(ws.cell(r, c)._style) for c in range(1, maxc + 1)}
    s_bulan, s_jml, s_ket, s_sem, s_th, s_item = (gaya(r) for r in (9, 10, 12, 13, 14, 15))
    h_item = ws.row_dimensions[15].height or 24
    ttd = {}
    for row in ws.iter_rows(min_row=12, max_row=17, min_col=23):
        for c in row:
            if c.value is not None:
                ttd[c.row - 13] = (c.column, cp(c._style), c.value)
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= 9:
            ws.unmerge_cells(str(m))
    ws.delete_rows(9, ws.max_row)

    def pakai(r, st, h=18):
        for c, s_ in st.items():
            ws.cell(r, c)._style = cp(s_)
            ws.cell(r, c).value = None
        rd = ws.row_dimensions[r]
        rd.height, rd.hidden, rd.outlineLevel = h, False, 0

    for r_ in range(9, 120):
        rd = ws.row_dimensions[r_]
        rd.hidden, rd.outlineLevel = False, 0

    # header hari selalu mulai Senin; gaya tiap hari diambil dari template
    gaya_hari = {}
    for c in range(4, 41):
        v = str(ws.cell(8, c).value or "").strip().lower()
        if v and v not in gaya_hari:
            gaya_hari[v] = cp(ws.cell(8, c)._style)
    for i, c in enumerate(range(4, 41)):
        nama = NAMA_HARI[i % 7]
        ws.cell(8, c).value = " " + nama
        if nama.lower() in gaya_hari:
            ws.cell(8, c)._style = cp(gaya_hari[nama.lower()])
    ws["B3"] = sekolah["nama"]
    ws["B4"] = f"SEMESTER {semester.upper()}"
    ws["B5"] = f"TAHUN PELAJARAN {tp.replace('/', '-')}"
    label = "Gasal" if semester == "ganjil" else "Genap"
    singkat = SINGKAT_BULAN.get(sid, SINGKAT_BULAN["sdit1"])
    r = awal = 9
    baris_tgl = []
    for i, b in enumerate(hasil):
        y, m = b["tahun"], b["bulan"]
        pakai(r, s_bulan)
        pakai(r + 1, s_bulan)
        for rr_ in (r, r + 1):          # bersihkan warna bawaan template di sel tanggal
            for col_ in range(4, 41):
                c_ = ws.cell(rr_, col_)
                c_.fill = PatternFill(fill_type=None)
                f_ = cp(c_.font)
                f_.color = None
                f_.bold = False
                c_.font = f_
        if i == 0:
            ws.cell(r, 2, y)
        ws.cell(r, 3, singkat[m])
        offset = dt.date(y, m, 1).weekday()
        nomor = {h: n for h, n in b["pertemuan"]}
        for h in b["hari"]:
            col = 4 + offset + h.day - 1
            w = warna_tanggal(h, status, sem)
            for rr, val in ((r, h.day), (r + 1, nomor.get(h))):
                c = ws.cell(rr, col, val)
                if w:
                    c.fill = PatternFill("solid", fgColor=w)
                    if gelap(w):
                        f = cp(c.font)
                        f.color = "FFFFFF"
                        c.font = f
            if h in nomor:
                f = cp(ws.cell(r + 1, col).font)
                f.bold = True
                ws.cell(r + 1, col).font = f
        n = len(b["pertemuan"])
        for k, v in enumerate([b["PK"], b["PE"], b["HK"], b["HL"], b["HK"] - b["HL"] - b["HE_sekolah"]]):
            ws.cell(r, 41 + k, v)
        ws.cell(r, 46, f"=AQ{r}-AR{r}-AS{r}")
        baris_tgl.append(r)
        r += 2
    akhir = r - 1
    ws.merge_cells(start_row=awal + 1, start_column=2, end_row=akhir, end_column=2)
    ws.cell(awal + 1, 2, label)
    ws.merge_cells(start_row=awal, start_column=47, end_row=akhir, end_column=47)
    ws.cell(awal, 47, f"=SUM(AT{awal}:AT{akhir})")
    pakai(r, s_jml)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=40)
    for k, col in enumerate("AO AP AQ AR AS AT".split()):
        c_ = ws.cell(r, 41 + k, f"=SUM({col}{awal}:{col}{akhir})")
        f_ = cp(c_.font)
        f_.sz = 7
        c_.font = f_
    # keterangan
    rk = r + 2
    pakai(rk, s_ket, 12.75)
    ws.cell(rk, 2, "KETERANGAN:")
    pakai(rk + 1, s_sem)
    ws.merge_cells(start_row=rk + 1, start_column=2, end_row=rk + 1, end_column=22)
    th = int(sem["mulai"][:4])
    ws.cell(rk + 1, 2, f"SEMESTER {label.upper()} ({th})")
    pakai(rk + 2, s_th)
    ws.merge_cells(start_row=rk + 2, start_column=2, end_row=rk + 2, end_column=6)
    ws.merge_cells(start_row=rk + 2, start_column=7, end_row=rk + 2, end_column=22)
    ws.cell(rk + 2, 2, "TANGGAL")
    ws.cell(rk + 2, 7, "KETERANGAN/AGENDA")
    rr = rk + 3
    for item in sem.get("keterangan") or [[fmt_tgl(tgl(a["dari"]), tgl(a["sampai"])), a["ket"]] for a in sem["agenda"]]:
        if item is None:
            ws.row_dimensions[rr].height = 24
            rr += 1
            continue
        pakai(rr, s_item, h_item)
        ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
        ws.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=22)
        ws.cell(rr, 2, item[0])
        ws.cell(rr, 7, item[1])
        rr += 1
    isi_ttd = {0: "Mengetahui,", 1: "Kepala Sekolah", 3: sekolah.get("kepala_sekolah") or "......................................",
               4: f"NIY. {sekolah.get('niy_kepala_sekolah') or '...................................'}"}
    for off, (col, st, _) in ttd.items():
        c = ws.cell(rk + 1 + off, col, isi_ttd.get(off, ""))
        c._style = cp(st)
    wb.save(out)


def sisip_data(xlsx, kunci, data):
    """Simpan data (json) di sheet tersembunyi '_data' agar bisa dibaca lagi di chat lain."""
    wb = openpyxl.load_workbook(xlsx)
    ws = wb["_data"] if "_data" in wb.sheetnames else wb.create_sheet("_data")
    ws.sheet_state = "hidden"
    teks = json.dumps(data, ensure_ascii=False)
    baris = 1
    while ws.cell(baris, 1).value not in (None, kunci):
        baris += 1
    potong = [teks[i:i + 30000] for i in range(0, len(teks), 30000)]
    ws.cell(baris, 1, kunci)
    for j in range(2, ws.max_column + 2):
        ws.cell(baris, j).value = None
    for j, bag in enumerate(potong):
        ws.cell(baris, 2 + j, bag)
    wb.active = 0
    wb.save(xlsx)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--sekolah", default="sdit1", choices=["sdit1", "sdit2"])
    p.add_argument("--semester", required=True, choices=["ganjil", "genap"])
    p.add_argument("--mapel", required=True)
    p.add_argument("--kelas", required=True)
    p.add_argument("--hari", required=True, help="mis. selasa atau selasa,kamis")
    p.add_argument("--guru", default="")
    p.add_argument("--jp", default=None, help="JP PER PERTEMUAN: 2  atau  selasa=2,kamis=3")
    p.add_argument("--jp-minggu", type=int, default=None,
                   help="total JP mapel per MINGGU (dari roster), untuk cek/mengisi JP per pertemuan")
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
    if a.jp is None:
        if a.jp_minggu is None:
            sys.exit("JP_BELUM_ADA: isi --jp (JP per pertemuan) atau --jp-minggu (total JP per minggu).")
        if a.jp_minggu % len(hari_mapel):
            sys.exit(f"JP_TIDAK_RATA: {a.jp_minggu} JP/minggu tidak bisa dibagi rata ke {len(hari_mapel)} pertemuan. "
                     "Tanyakan JP tiap hari ke guru, lalu pakai --jp senin=..,rabu=..")
        a.jp = str(a.jp_minggu // len(hari_mapel))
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
    kurang = [NAMA_HARI[h] for h in hari_mapel if h not in jp_hari]
    if kurang:
        sys.exit(f"JP_SALAH: JP untuk hari {', '.join(kurang)} belum diisi.")
    if a.jp_minggu is not None and sum(jp_hari[h] for h in hari_mapel) != a.jp_minggu:
        rinci = ", ".join(f"{NAMA_HARI[h]} {jp_hari[h]}" for h in sorted(hari_mapel))
        sys.exit(f"JP_TIDAK_COCOK: JP per pertemuan ({rinci}) berjumlah {sum(jp_hari[h] for h in hari_mapel)} JP/minggu, "
                 f"tapi roster menyebut {a.jp_minggu} JP/minggu. Konfirmasi ke guru.")
    sekolah = json.load(open(os.path.join(BASE, "data", "sekolah.json"), encoding="utf-8"))[a.sekolah]
    pv = os.path.join(BASE, "data", "sekolah_privat.json")
    if os.path.exists(pv):
        sekolah.update(json.load(open(pv, encoding="utf-8")).get(a.sekolah, {}))
    if not sekolah.get("kepala_sekolah"):
        sekolah["kepala_sekolah"] = "......................................"
    data, sem, status = muat_kaldik(a.kaldik, a.semester, a.sekolah)
    hasil = hitung(sem, status, hari_mapel)
    for path in (a.out, a.json):
        if path and os.path.dirname(path):
            os.makedirs(os.path.dirname(path), exist_ok=True)
    def mulai_agenda(kata):
        for ag in sem["agenda"]:
            if kata in ag["ket"].upper():
                return ag["dari"]
        return None
    tpl = os.path.join(BASE, "template", a.sekolah, "he.xlsx")
    catatan = []
    if not os.path.exists(tpl):
        tpl = os.path.join(BASE, "template", "sdit1", "he.xlsx")
        catatan.append(f"Template HE {a.sekolah} belum ada; memakai format SDIT 1.")
    if os.path.exists(tpl):
        tulis_xlsx_template(tpl, a.out, a.sekolah, sekolah, a.semester, data["tahun_pelajaran"],
                            a.mapel, a.kelas, hasil, sem, status)
    else:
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
    if sem.get("peringatan"):
        catatan.append(sem["peringatan"])
    ringkas["catatan"] = catatan
    ringkas["jp_per_minggu"] = sum(jp_hari[h] for h in hari_mapel)
    ringkas["jp_per_hari"] = {NAMA_HARI[h]: jp_hari[h] for h in sorted(hari_mapel)}
    ringkas["total_jp"] = sum(jp_hari[h.weekday()] for b in hasil for h, _ in b["pertemuan"])
    if True:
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
        if a.json:
            json.dump(data_he, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            ringkas["file_json"] = a.json
    sisip_data(a.out, "he", data_he)
    if os.environ.get("HE_LENGKAP"):
        print(json.dumps(ringkas, ensure_ascii=False, indent=1))
        return
    from collections import OrderedDict
    alasan = OrderedDict()
    for t in ringkas["tidak_dihitung"]:
        tg, ket = t.split(": ", 1)
        d, bln = tg.split(" ", 1)
        alasan.setdefault(ket, []).append(f"{d}/{BULAN_PANJANG.index(bln)}")
    rinci = ", ".join(f"{NAMA_HARI[h]} {jp_hari[h]}" for h in sorted(hari_mapel))
    baris = [f"FILE {a.out}",
             f"TOTAL {ringkas['total_pertemuan']} pertemuan = {ringkas['total_jp']} JP ({rinci} JP/pertemuan; {ringkas['jp_per_minggu']} JP/minggu)",
             "PER BULAN " + " | ".join(f"{b['bulan'].split()[0][:3]} {b['pertemuan']}: {','.join(map(str, b['tanggal'])) or '-'}" for b in ringkas["per_bulan"]),
             "TIDAK DIHITUNG " + " | ".join(f"{k}: {', '.join(v)}" for k, v in alasan.items())]
    if catatan:
        baris.append("CATATAN " + " ".join(catatan))
    print("\n".join(baris))


if __name__ == "__main__":
    main()
