#!/usr/bin/env python3
"""Pembagian JP per bab (dari HE) + ATP, PROTA, PROSEM format SDIT Ibnul Qayyim.

Pemakaian:
  python3 perangkat.py --spec spec.json --outdir hasil/

spec.json (ditulis Claude dari jawaban guru):
{
  "sekolah": "sdit1", "mapel": "Pendidikan Pancasila", "kelas": "1A", "fase": "A",
  "guru": "", "niy_guru": "", "tanggal_ttd": {"ganjil": "6 Juli 2026", "genap": "4 Januari 2027"},
  "cp": "Pada akhir fase A, ...",
  "elemen": [{"nama": "Pancasila", "deskripsi": "Murid mampu ..."}],
  "he": {"ganjil": "he_ganjil.json", "genap": null},
  "cadangan": {"ganjil": 0, "genap": 0},
  "jp_sumatif": 2,
  "bab": [
    {"semester": "ganjil", "judul": "Aku dan Teman-temanku",
     "subbab": ["Diriku", "Teman-temanku"],
     "tp": ["Mengenal diri sendiri", "..."],
     "atp": ["(opsional, default = tp)"],
     "bobot": 1, "pertemuan": null}
  ],
  "dokumen": ["atp", "prota", "prosem"]
}
"pertemuan" (opsional) = jumlah pertemuan yang dikunci guru untuk bab itu.
Mencetak ringkasan JSON dan menyimpan pembagian.json (dipakai untuk RPM).
"""
import argparse, copy, datetime as dt, json, os, re, sys
import docx
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import openpyxl
from openpyxl.styles import Font
from copy import copy as ccopy

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = os.path.join(BASE, "template")
CATATAN = []


def muat_sekolah(sid):
    """data/sekolah.json (publik) ditimpa data/sekolah_privat.json (dari SKILL.md) bila ada."""
    d = json.load(open(os.path.join(BASE, "data", "sekolah.json"), encoding="utf-8")).get(sid, {})
    pv = os.path.join(BASE, "data", "sekolah_privat.json")
    if os.path.exists(pv):
        d.update(json.load(open(pv, encoding="utf-8")).get(sid, {}))
    d.setdefault("kepala_sekolah", "")
    if not d.get("kepala_sekolah"):
        d["kepala_sekolah"] = "......................................"
    return d


def cari_template(sid, nama):
    """Template per sekolah: template/<sid>/<nama>; jika belum ada pakai sdit1."""
    p = os.path.join(TPL, sid, nama)
    if os.path.exists(p):
        return p, None
    note = f"Template {nama} untuk {sid} belum ada; sementara memakai kop/template SDIT Ibnul Qayyim Makassar."
    if note not in CATATAN:
        CATATAN.append(note)
    return os.path.join(TPL, "sdit1", nama), note
BULAN = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
         "September", "Oktober", "November", "Desember"]
SEM_LABEL = {"ganjil": "1 (Ganjil)", "genap": "2 (Genap)"}


# ---------------------------------------------------------------- pembagian
def bagi(bab_sem, he, cadangan):
    """Bagikan pertemuan efektif HE ke bab secara berurutan."""
    pert = he["pertemuan"] if he else []
    pasca = []
    if he and he.get("sas_mulai"):   # pertemuan setelah SAS dimulai tidak dipakai untuk materi baru
        pasca = [m for m in pert if m["tanggal"] >= he["sas_mulai"]]
        pert = [m for m in pert if m["tanggal"] < he["sas_mulai"]]
    n = len(pert) - cadangan
    if he and n < len(bab_sem):
        sys.exit(f"PERTEMUAN_KURANG: hanya {len(pert)} pertemuan untuk {len(bab_sem)} bab.")
    jumlah = [b.get("pertemuan") for b in bab_sem]
    if he:
        terkunci = sum(j for j in jumlah if j)
        bebas = [i for i, j in enumerate(jumlah) if not j]
        sisa = n - terkunci
        if sisa < len(bebas):
            sys.exit("PERTEMUAN_KURANG: jumlah pertemuan yang dikunci melebihi HE.")
        if bebas:
            bobot = [float(bab_sem[i].get("bobot") or len(bab_sem[i].get("tp") or []) or 1) for i in bebas]
            tot = sum(bobot)
            raw = [sisa * w / tot for w in bobot]
            alok = [max(1, int(x)) for x in raw]
            urut = sorted(range(len(bebas)), key=lambda k: raw[k] - int(raw[k]), reverse=True)
            k = 0
            while sum(alok) < sisa:
                alok[urut[k % len(urut)]] += 1
                k += 1
            while sum(alok) > sisa:
                j = max(range(len(alok)), key=lambda q: alok[q])
                alok[j] -= 1
            for i, a in zip(bebas, alok):
                jumlah[i] = a
        elif terkunci != n:
            cadangan = len(pert) - terkunci
    hasil, idx = [], 0
    for b, j in zip(bab_sem, jumlah):
        mlist = pert[idx: idx + j] if he else []
        idx += j if he else 0
        hasil.append({**b, "pertemuan_list": mlist,
                      "jml_pertemuan": len(mlist) if he else None,
                      "jp": sum(m["jp"] for m in mlist) if he else None})
    cad = (pert[idx:] + pasca) if he else []
    return hasil, cad


def susun(spec, he_data):
    out = {}
    for sem in ("ganjil", "genap"):
        bab_sem = [b for b in spec["bab"] if b.get("semester", "ganjil") == sem]
        if not bab_sem:
            continue
        he = he_data.get(sem)
        cad_n = int((spec.get("cadangan") or {}).get(sem, 0))
        hasil, cad = bagi(bab_sem, he, cad_n)
        out[sem] = {"bab": hasil, "cadangan": cad, "he": he}
    return out


# ---------------------------------------------------------------- docx utils
def bersih_id(el):
    """Hapus paraId/textId & bookmark pada salinan baris agar Word tidak menganggap file rusak."""
    for x in el.iter():
        for att in list(x.attrib):
            if att.endswith("}paraId") or att.endswith("}textId"):
                del x.attrib[att]
    for tag in ("w:bookmarkStart", "w:bookmarkEnd"):
        for b in list(el.iter(qn(tag))):
            b.getparent().remove(b)
    return el


def hapus_paraid(doc):
    for x in doc.element.body.iter():
        for att in list(x.attrib):
            if att.endswith("}paraId") or att.endswith("}textId"):
                del x.attrib[att]


def set_par(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def num_id(p):
    n = p._p.find(".//" + qn("w:numId"))
    return None if n is None else n.get(qn("w:val"))


def new_num(doc, old):
    """Buat daftar bernomor baru (mulai dari 1) dengan format sama seperti numId `old`."""
    import random
    numbering = doc.part.numbering_part.element
    absid = None
    for num in numbering.findall(qn("w:num")):
        if num.get(qn("w:numId")) == old:
            absid = num.find(qn("w:abstractNumId")).get(qn("w:val"))
    abs_el = None
    for an in numbering.findall(qn("w:abstractNum")):
        if an.get(qn("w:abstractNumId")) == absid:
            abs_el = an
    abs_ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
    new_abs = str(max(abs_ids) + 1)
    clone = copy.deepcopy(abs_el)
    clone.set(qn("w:abstractNumId"), new_abs)
    nsid = clone.find(qn("w:nsid"))
    if nsid is not None:
        nsid.set(qn("w:val"), "%08X" % random.getrandbits(32))
    for tag in ("w:numStyleLink", "w:styleLink"):
        for el in clone.findall(qn(tag)):
            clone.remove(el)
    numbering.findall(qn("w:abstractNum"))[-1].addnext(clone)
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    nid = str(max(ids) + 1)
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), nid)
    a = OxmlElement("w:abstractNumId")
    a.set(qn("w:val"), new_abs)
    num.append(a)
    numbering.append(num)
    return nid


def isi_list(doc, cell, items, restart=True):
    """Ganti paragraf bernomor di sel dengan items (format paragraf pertama dipertahankan)."""
    lst = [p for p in cell.paragraphs if num_id(p)]
    if not lst:
        return
    proto = copy.deepcopy(lst[0]._p)
    anchor = lst[0]._p.getprevious()
    parent = lst[0]._p.getparent()
    pos = list(parent).index(lst[0]._p)
    for p in lst:
        parent.remove(p._p)
    nid = new_num(doc, num_id(lst[0])) if restart else None
    for i, it in enumerate(items):
        el = bersih_id(copy.deepcopy(proto))
        parent.insert(pos + i, el)
        par = docx.text.paragraph.Paragraph(el, cell._tc)
        set_par(par, it)
        if nid:
            el.find(".//" + qn("w:numId")).set(qn("w:val"), nid)


def ganti_textbox(doc, lama, baru):
    for tb in doc.element.body.iter(qn("w:txbxContent")):
        for p in tb.iter(qn("w:p")):
            ts = list(p.iter(qn("w:t")))
            full = "".join(t.text or "" for t in ts)
            if lama in full and ts:
                ts[0].text = full.replace(lama, baru)
                for t in ts[1:]:
                    t.text = ""


def isi_identitas(doc, label, nilai):
    for p in doc.paragraphs:
        if p.text.strip().startswith(label) and ":" in p.text and p.style.name != "Heading 3":
            set_par(p, f"{label}\t: {nilai}")
            return


def isi_ttd(table, sekolah, spec, tanggal):
    cells = table.rows[0].cells
    kiri, kanan = cells[0].paragraphs, cells[-1].paragraphs
    teks = lambda ps: [p.text for p in ps]
    for ps, nama, niy in ((kiri, sekolah["kepala_sekolah"], sekolah.get("niy_kepala_sekolah", "")),
                          (kanan, spec.get("guru") or "......................................",
                           spec.get("niy_guru") or "...................................")):
        named = [p for p in ps if p.text.strip() and not p.text.strip().startswith(("Mengetahui", "Kepala", "Guru", "Makassar", "NIY"))]
        if named:
            set_par(named[-1], nama)
        for p in ps:
            if p.text.strip().startswith("NIY"):
                set_par(p, f"NIY. {niy}")
            if p.text.strip().startswith("Makassar"):
                set_par(p, f"{sekolah.get('kota', 'Makassar')}, {tanggal}")


def jp_txt(v):
    return f"{v} JP" if v is not None else "… JP"


# ---------------------------------------------------------------- ATP
def buat_atp(spec, sekolah, pemb, out):
    doc = docx.Document(cari_template(spec.get("sekolah", "sdit1"), "atp.docx")[0])
    isi_identitas(doc, "Nama Sekolah", sekolah["nama"])
    isi_identitas(doc, "Nama Penyusun", spec.get("guru") or "")
    isi_identitas(doc, "Mata Pelajaran", spec["mapel"])
    isi_identitas(doc, "Fase - Kelas", f"{spec['fase']} - {spec['kelas']}")
    isi_identitas(doc, "Tahun Penyusunan", spec.get("tahun_pelajaran", "2026/2027"))
    for p in doc.paragraphs:
        if p.text.startswith("CAPAIAN PEMBELAJARAN"):
            set_par(p, f"CAPAIAN PEMBELAJARAN MATA PELAJARAN {spec['mapel'].upper()} FASE {spec['fase'].upper()}")
        elif p.text.startswith("Pada akhir fase"):
            set_par(p, spec.get("cp", ""))
    # elemen
    t = doc.tables[0]
    isi_tabel_baris(t, 1, [[e["nama"], e["deskripsi"]] for e in spec.get("elemen", [])])
    # TP/ATP
    t = doc.tables[1]
    rows = t.rows
    proto, total = copy.deepcopy(rows[1]._tr), rows[-1]._tr
    for r in list(rows)[1:-1]:
        t._tbl.remove(r._tr)
    semua, tot = [], 0
    for sem in ("ganjil", "genap"):
        for b in pemb.get(sem, {}).get("bab", []):
            semua.append(b)
            tot += b["jp"] or 0
    for b in semua:
        tr = bersih_id(copy.deepcopy(proto))
        total.addprevious(tr)
        row = docx.table._Row(tr, t)
        c = row.cells
        isi_list(doc, c[1], b.get("tp") or ["…"])
        isi_list(doc, c[2], b.get("atp") or b.get("tp") or ["…"])
        ps = c[3].paragraphs
        set_par(ps[0], b["judul"])
        isi_list(doc, c[3], b.get("subbab") or ["…"])
        set_par(c[4].paragraphs[0], jp_txt(b["jp"]))
    tr = docx.table._Row(total, t)
    lengkap = all(b["jp"] is not None for b in semua)
    set_par(tr.cells[-1].paragraphs[0], f"{tot} JP" if lengkap else f"{tot} JP + … JP")
    isi_ttd(doc.tables[2], sekolah, spec, (spec.get("tanggal_ttd") or {}).get("ganjil", "...................."))
    hapus_paraid(doc)
    doc.save(out)


def isi_tabel_baris(t, mulai, data):
    rows = t.rows
    proto = copy.deepcopy(rows[mulai]._tr)
    for r in list(rows)[mulai:]:
        t._tbl.remove(r._tr)
    for vals in data:
        tr = bersih_id(copy.deepcopy(proto))
        t._tbl.append(tr)
        row = docx.table._Row(tr, t)
        for c, v in zip(row.cells, vals):
            set_par(c.paragraphs[0], v)
            for p in c.paragraphs[1:]:
                p._p.getparent().remove(p._p)


# ---------------------------------------------------------------- PROTA
def buat_prota(spec, sekolah, pemb, out):
    doc = docx.Document(cari_template(spec.get("sekolah", "sdit1"), "prota.docx")[0])
    ganti_textbox(doc, "PENDIDIKAN PANCASILA", spec["mapel"].upper())
    isi_identitas(doc, "Nama Sekolah", sekolah["nama"])
    isi_identitas(doc, "Nama Penyusun", spec.get("guru") or "")
    isi_identitas(doc, "Mata Pelajaran", spec["mapel"])
    isi_identitas(doc, "Fase - Kelas", f"{spec['fase']} - {spec['kelas']}")
    isi_identitas(doc, "Semester", "1 & 2 (Ganjil & Genap)")
    isi_identitas(doc, "Tahun Penyusunan", spec.get("tahun_pelajaran", "2026/2027"))
    t = doc.tables[0]
    R = [copy.deepcopy(r._tr) for r in t.rows]
    P = {"bab1": R[1], "sum": R[2], "bab": R[3], "jml": R[5], "cad": R[10], "tot": R[12]}
    for r in list(t.rows)[1:]:
        t._tbl.remove(r._tr)
    jps = spec.get("jp_sumatif", 2)

    def tambah(kind, vals):
        tr = bersih_id(copy.deepcopy(P[kind]))
        t._tbl.append(tr)
        row = docx.table._Row(tr, t)
        cells = row.cells
        for i, v in vals.items():
            set_par(cells[i].paragraphs[0], v)

    no, total, total_ok = 0, 0, True
    for sem in ("ganjil", "genap"):
        info = pemb.get(sem)
        if not info:
            continue
        he = info["he"]
        sem_jp, first = 0, True
        tgl_sts = dt.date.fromisoformat(he["sts_mulai"]) if he and he.get("sts_mulai") else None
        sts_label = f"Sumatif Tengah Semester (STS) {sem.capitalize()}"
        sas_label = "Penilaian Akhir Semester (SAS) Ganjil" if sem == "ganjil" else "Penilaian Akhir Tahun (PAT)"
        # STS disisipkan setelah bab yang sedang berjalan saat STS
        bab = info["bab"]
        pos_sts = max(1, (len(bab) + 1) // 2)
        if he and tgl_sts:
            pos_sts = 1
            for i, b in enumerate(bab):
                if b["pertemuan_list"] and dt.date.fromisoformat(b["pertemuan_list"][-1]["tanggal"]) < tgl_sts:
                    pos_sts = i + 1
        for i, b in enumerate(bab):
            no += 1
            vals = {1: str(no), 2: b["judul"], 3: jp_txt(b["jp"]),
                    4: f"{b['jml_pertemuan']} Pertemuan" if b["jml_pertemuan"] is not None else "… Pertemuan"}
            if first:
                vals[0] = SEM_LABEL[sem]
            tambah("bab1" if first else "bab", vals)
            first = False
            if b["jp"] is None:
                total_ok = False
            sem_jp += b["jp"] or 0
            if i + 1 == pos_sts:
                tambah("sum", {2: sts_label, 3: f"{jps} JP", 4: "1 Pertemuan"})
                sem_jp += jps
        if info["cadangan"]:
            jpc = sum(m["jp"] for m in info["cadangan"])
            tambah("cad", {2: "Cadangan / Review Materi", 3: f"{jpc} JP",
                           4: f"{len(info['cadangan'])} Pertemuan"})
            sem_jp += jpc
        tambah("sum", {2: sas_label, 3: f"{jps} JP", 4: "1 Pertemuan"})
        sem_jp += jps
        tambah("jml", {2: f"Jumlah Semester {sem.capitalize()}",
                       3: f"{sem_jp} JP" if he else "… JP"})
        total += sem_jp
    tambah("tot", {3: f"{total} JP" if total_ok else f"{total} JP + … JP"})
    isi_ttd(doc.tables[1], sekolah, spec, (spec.get("tanggal_ttd") or {}).get("ganjil", "...................."))
    hapus_paraid(doc)
    doc.save(out)


# ---------------------------------------------------------------- PROSEM
def geser_blok(ws, mulai, lama, baru):
    """Ubah jumlah baris blok (mulai..mulai+lama-1) menjadi baru; merge & tinggi di bawahnya ikut bergeser."""
    d = baru - lama
    if d == 0:
        return
    merges = [m for m in ws.merged_cells.ranges if m.min_row >= mulai + min(lama, baru)]
    simpan = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in merges]
    for m in list(merges):
        ws.unmerge_cells(str(m))
    tinggi = {r: ws.row_dimensions[r].height for r in range(mulai, ws.max_row + 1)}
    if d > 0:
        ws.insert_rows(mulai + lama, d)
        for k in range(d):
            for col in range(1, ws.max_column + 1):
                src = ws.cell(mulai, col)
                dst = ws.cell(mulai + lama + k, col)
                dst._style = ccopy(src._style)
    else:
        ws.delete_rows(mulai + baru, -d)
    for r, h in tinggi.items():
        if r >= mulai + lama:
            ws.row_dimensions[r + d].height = h
    for (a, b, c, e) in simpan:
        ws.merge_cells(start_row=a + d, start_column=b, end_row=c + d, end_column=e)


def buat_prosem(spec, sekolah, pemb, out):
    wb = openpyxl.load_workbook(cari_template(spec.get("sekolah", "sdit1"), "prosem.xlsx")[0])
    sheets = {"ganjil": wb["Semester 1"], "genap": wb["Semester 2"]}
    dibuat = []
    for sem, ws in sheets.items():
        info = pemb.get(sem)
        if not info or not info["he"]:
            if info:
                CATATAN.append(f"PROSEM semester {sem} tidak dibuat: HE {sem} belum ada.")
            wb.remove(ws)
            continue
        dibuat.append(sem)
        ws["B3"] = f"MATA PELAJARAN : {spec['mapel'].upper()}"
        ws["C5"] = f": {sekolah['nama']}"
        ws["C6"] = f": {spec.get('guru') or ''}"
        ws["C7"] = f": {spec['mapel']}"
        ws["C8"] = f": {spec['fase']} - {spec['kelas']}"
        ws["C9"] = f": {SEM_LABEL[sem]}"
        ws["B12"] = f"Capaian Pembelajaran Mata Pelajaran {spec['mapel']} Fase {spec['fase']}"
        ws["B13"] = spec.get("cp", "")
        el = spec.get("elemen", [])
        geser_blok(ws, 16, 4, max(1, len(el)))
        ws.row_dimensions[13].height = max(30, 19 * (len(spec.get("cp", "")) // 150 + 1))
        if not el:
            ws.cell(16, 2, "")
            ws.cell(16, 3, "")
        for i, e in enumerate(el):
            ws.cell(16 + i, 2, e["nama"])
            ws.cell(16 + i, 3, e["deskripsi"])
            baris = max(len(e["deskripsi"]) // 110 + 1, len(e["nama"]) // 32 + 1)
            ws.row_dimensions[16 + i].height = 19 * baris
        off = max(1, len(el)) - 4
        r0 = 24 + off
        bab = info["bab"]
        n_lama = 3 if sem == "ganjil" else 4
        geser_blok(ws, r0, n_lama, len(bab))
        bulan = [b["bulan"] for b in info["he"]["bulan"]]
        for i, b in enumerate(bab):
            r = r0 + i
            awal_no = len(pemb["ganjil"]["bab"]) if sem == "genap" and "ganjil" in pemb else 0
            ws.cell(r, 1, f"{awal_no + i + 1}.")
            atp = b.get("atp") or b.get("tp") or []
            ws.cell(r, 2, "Murid mampu:\n" + "\n".join(f"{k+1}. {x}" for k, x in enumerate(atp)))
            sub = b.get("subbab") or []
            ws.cell(r, 3, b["judul"] + "\n\n" + "\n".join(f"{chr(65+k)}. {x}" for k, x in enumerate(sub)))
            ws.cell(r, 4, jp_txt(b["jp"]))
            for col in range(5, 35):
                ws.cell(r, col).value = None
            for m in b["pertemuan_list"]:
                bi = bulan.index(m["bulan"])
                ws.cell(r, 5 + bi * 5 + m["pekan_ke"] - 1, "√")
            baris = max(len(atp), len(sub) + 2) + 1
            ws.row_dimensions[r].height = max(15, 18 * baris)
        rt = r0 + len(bab)
        ws.cell(rt, 4, f"{sum(b['jp'] or 0 for b in bab)} JP")
        # tanda tangan
        for row in ws.iter_rows(min_row=rt + 1, max_row=ws.max_row):
            for c in row:
                v = c.value
                if not isinstance(v, str):
                    continue
                if v.startswith("Makassar"):
                    c.value = f"{sekolah.get('kota', 'Makassar')}, {(spec.get('tanggal_ttd') or {}).get(sem, '....................')}"
                elif v.startswith("Kepala SDIT"):
                    c.value = f"Kepala {sekolah['nama'].title().replace('Sdit', 'SDIT')}"
                elif v.startswith("NAMA KEPALA"):
                    c.value = sekolah["kepala_sekolah"]
                elif v.startswith("NIY") and c.column < 10:
                    c.value = f"NIY. {sekolah.get('niy_kepala_sekolah', '')}"
                elif v.startswith("NIY"):
                    c.value = f"NIY. {spec.get('niy_guru') or '...................................'}"
                elif c.column >= 10 and v.startswith(("Nama Lengkap", "NAMA GURU")):
                    c.value = spec.get("guru") or "......................................"
    for sem in dibuat:
        ws = sheets[sem]
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    if dibuat:
        wb.save(out)
    return dibuat


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--outdir", default=".")
    a = ap.parse_args()
    spec = json.load(open(a.spec, encoding="utf-8"))
    sekolah = muat_sekolah(spec.get("sekolah", "sdit1"))
    he_data = {}
    for sem, path in (spec.get("he") or {}).items():
        if path and path.lower().endswith(".xlsx"):
            wbx = openpyxl.load_workbook(path)
            if "_data" not in wbx.sheetnames:
                sys.exit(f"DATA_TIDAK_ADA: {path} tidak berisi data HE. Buat ulang HE dengan skill.")
            row = next(r for r in wbx["_data"].iter_rows(values_only=True) if r and r[0] == "he")
            he_data[sem] = json.loads("".join(str(x) for x in row[1:] if x))
        elif path:
            he_data[sem] = json.load(open(path, encoding="utf-8"))
            spec.setdefault("tahun_pelajaran", he_data[sem]["tahun_pelajaran"])
    pemb = susun(spec, he_data)
    os.makedirs(a.outdir, exist_ok=True)
    aman = lambda x: re.sub(r"[^A-Za-z0-9]+", "_", str(x)).strip("_")
    tag = f"{aman(spec['mapel'].upper())}_{aman(spec['kelas'])}_{aman(spec.get('tahun_pelajaran', '2026/2027'))}"
    dok = spec.get("dokumen") or ["atp", "prota", "prosem"]
    files = []
    if "atp" in dok:
        f = os.path.join(a.outdir, f"ATP_{tag}.docx"); buat_atp(spec, sekolah, pemb, f); files.append(f)
    if "prota" in dok:
        f = os.path.join(a.outdir, f"PROTA_{tag}.docx"); buat_prota(spec, sekolah, pemb, f); files.append(f)
    if "prosem" in dok:
        f = os.path.join(a.outdir, f"PROSEM_{tag}.xlsx")
        if buat_prosem(spec, sekolah, pemb, f):
            files.append(f)
        else:
            CATATAN.append("PROSEM tidak dibuat: belum ada HE untuk semester mana pun.")
    ringkas = {"file": files, "semester": {}, "catatan": CATATAN}
    simpan = {"mapel": spec["mapel"], "kelas": spec["kelas"], "fase": spec["fase"], "semester": {}}
    for sem, info in pemb.items():
        ringkas["semester"][sem] = {
            "he_tersedia": bool(info["he"]),
            "bab": [{"judul": b["judul"], "pertemuan": b["jml_pertemuan"], "jp": b["jp"],
                     "tanggal": [m["tanggal"] for m in b["pertemuan_list"]]} for b in info["bab"]],
            "cadangan": len(info["cadangan"]),
        }
        simpan["semester"][sem] = info["bab"] and [{k: v for k, v in b.items()} for b in info["bab"]]
    pf = os.path.join(a.outdir, f"pembagian_{tag}.json")
    json.dump(simpan, open(pf, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    ringkas["file_pembagian"] = pf
    prosem = [f for f in files if f.endswith(".xlsx")]
    if prosem:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from hari_efektif import sisip_data
        sisip_data(prosem[0], "pembagian", simpan)
        sisip_data(prosem[0], "spec", {k: v for k, v in spec.items() if k != "he"})
        for sem, d in he_data.items():
            sisip_data(prosem[0], f"he_{sem}", d)
    if os.environ.get("HE_LENGKAP"):
        print(json.dumps(ringkas, ensure_ascii=False, indent=1))
        return
    baris = ["FILE " + ", ".join(files), "PEMBAGIAN (internal) " + pf]
    for sem, v in ringkas["semester"].items():
        for b in v["bab"]:
            tg = b["tanggal"]
            rentang = f"{tg[0][8:]}/{int(tg[0][5:7])}-{tg[-1][8:]}/{int(tg[-1][5:7])}" if tg else "-"
            baris.append(f"{sem} | {b['judul']} | {b['pertemuan'] if b['pertemuan'] is not None else '…'} pert | {b['jp'] if b['jp'] is not None else '…'} JP | {rentang}")
        if v["cadangan"]:
            baris.append(f"{sem} | cadangan/review | {v['cadangan']} pert")
    if CATATAN:
        baris.append("CATATAN " + " ".join(CATATAN))
    print("\n".join(baris))


if __name__ == "__main__":
    main()
