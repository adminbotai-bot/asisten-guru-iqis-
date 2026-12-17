#!/usr/bin/env python3
"""Isi template RPM (Rencana Pembelajaran Mendalam) SDIT Ibnul Qayyim dari file JSON.

  python3 rpm.py --isi rpm_isi.json --out RPM_IPAS_4C_BAB_2.docx

Struktur rpm_isi.json: lihat modul/rpm.md. Ringkasnya:
{
  "sekolah": "sdit1", "mapel_singkat": "IPAS", "fase": "B", "kelas": "4C",
  "tahun_pelajaran": "2026/2027", "guru": "", "niy_guru": "", "tanggal_ttd": "",
  "blok": [ {"tipe": "...", ...}, ... ]
}
Teks boleh memakai **tebal**.
"""
import argparse, copy, json, os, re, sys
import docx
from docx.oxml.ns import qn

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from perangkat import new_num, num_id, isi_ttd, cari_template, muat_sekolah, bersih_id, hapus_paraid, BASE  # noqa: E402

W_P, W_R, W_T, W_TBL, W_TR, W_TC = (qn("w:p"), qn("w:r"), qn("w:t"), qn("w:tbl"), qn("w:tr"), qn("w:tc"))


def set_rich(p_el, text):
    """Isi paragraf (elemen w:p) dengan teks; **x** jadi tebal. Format run pertama dipakai."""
    runs = p_el.findall(W_R)
    rpr = None
    if runs:
        r0 = runs[0].find(qn("w:rPr"))
        rpr = copy.deepcopy(r0) if r0 is not None else None
    for r in p_el.findall(W_R):
        p_el.remove(r)
    for hl in p_el.findall(qn("w:hyperlink")):
        p_el.remove(hl)
    if rpr is not None and "**" in (text or ""):
        for b in rpr.findall(qn("w:b")) + rpr.findall(qn("w:bCs")):
            rpr.remove(b)
    parts = re.split(r"(\*\*[^*]+\*\*)", text or "")
    for part in parts:
        if not part:
            continue
        bold = part.startswith("**") and part.endswith("**")
        s = part[2:-2] if bold else part
        r = docx.oxml.OxmlElement("w:r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        if bold:
            rp = r.find(qn("w:rPr"))
            if rp is None:
                rp = docx.oxml.OxmlElement("w:rPr")
                r.insert(0, rp)
            if rp.find(qn("w:b")) is None:
                rp.insert(0, docx.oxml.OxmlElement("w:b"))
        t = docx.oxml.OxmlElement("w:t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = s
        r.append(t)
        p_el.append(r)


JUDUL_BAGIAN = {
    "A": "A. IDENTITAS MODUL", "B": "B. IDENTIFIKASI MURID", "C": "C. MATERI PELAJARAN",
    "D": "D. DIMENSI PROFIL LULUSAN", "E": "E. DESAIN PEMBELAJARAN",
    "F": "F. PENGALAMAN BELAJAR (RINCIAN PER PERTEMUAN)", "G": "G. LKM (Lembar Kerja Murid)",
    "H": "H. ASESMEN", "I": "I. PENGAYAAN DAN REMEDIAL", "J": "J. REFLEKSI DIRI MURID DAN GURU",
    "K": "K. LAMPIRAN",
}
SALAM = "Guru membuka kelas dengan salam, ketua kelas memimpin doa belajar, lalu guru memeriksa kehadiran."
DOA = "Guru mengajak murid membaca doa kafaratul majelis, lalu menutup pelajaran dengan salam."


def paras(tc):
    return [c for c in tc if c.tag == W_P]


def first_tc(tr):
    return tr.find(W_TC)


def kosongkan_tc(tc):
    """Hapus semua isi sel kecuali tcPr; kembalikan tc."""
    for ch in list(tc):
        if ch.tag != qn("w:tcPr"):
            tc.remove(ch)
    return tc


class RPM:
    def __init__(self, template):
        self.doc = docx.Document(template)
        body = self.doc.element.body
        tbls = [c for c in body if c.tag == W_TBL]
        self.tbl, self.ttd_tbl = tbls[0], tbls[1]
        rows = self.tbl.findall(W_TR)
        cp = lambda i: copy.deepcopy(rows[i])
        self.P = {
            "bagian_utama": cp(0), "bagian": cp(1), "kv": cp(2), "paragraf": cp(6),
            "daftar": cp(7), "tabel2": cp(9), "pertemuan": cp(13), "kegiatan": cp(15),
            "kegiatan_diff": cp(19), "subjudul_poin": cp(29), "subjudul": cp(30),
            "tabel5": cp(39), "poin_tebal": cp(45), "poin": cp(49), "tabel4": cp(54),
            "teks": cp(64), "teks_h": cp(26),
        }
        for r in rows:
            self.tbl.remove(r)

    # ------------------------------------------------------------ helpers
    def add_row(self, kind):
        tr = bersih_id(copy.deepcopy(self.P[kind]))
        for h in list(tr.iter(qn("w:trHeight"))):
            h.getparent().remove(h)
        self.tbl.append(tr)
        return tr, first_tc(tr)

    def p_proto(self, kind, pred):
        tc = first_tc(self.P[kind])
        for p in tc.iter(W_P):
            if pred(p):
                return copy.deepcopy(p)
        return copy.deepcopy(paras(tc)[0])

    @staticmethod
    def teks_p(p):
        return "".join(t.text or "" for t in p.iter(W_T))

    def daftar_ke(self, tc, kind, items, start_after=None):
        proto = self.p_proto(kind, lambda p: p.find(".//" + qn("w:numId")) is not None)
        old = proto.find(".//" + qn("w:numId")).get(qn("w:val"))
        nid = new_num(self.doc, old)
        for it in items:
            p = copy.deepcopy(proto)
            p.find(".//" + qn("w:numId")).set(qn("w:val"), nid)
            set_rich(p, it)
            tc.append(p)

    # ------------------------------------------------------------ blok
    def judul(self, kind, text):
        tr, tc = self.add_row(kind)
        p = paras(tc)[-1] if kind == "subjudul_poin" else paras(tc)[0]
        for extra in paras(tc):
            if extra is not p:
                tc.remove(extra)
        set_rich(p, text)

    def paragraf(self, text):
        tr, tc = self.add_row("paragraf")
        p = paras(tc)[0]
        set_rich(p, text)

    def daftar(self, items, kind="daftar"):
        tr, tc = self.add_row(kind)
        kosongkan_tc(tc)
        self.daftar_ke(tc, kind, items)
        if kind == "daftar":
            tc.append(docx.oxml.OxmlElement("w:p"))

    def kegiatan(self, judul, isi):
        tr, tc = self.add_row("kegiatan")
        head = self.p_proto("kegiatan", lambda p: "Kegiatan" in self.teks_p(p))
        label = self.p_proto("kegiatan", lambda p: "Learning" in self.teks_p(p))
        item = self.p_proto("kegiatan", lambda p: p.find(".//" + qn("w:numId")) is not None
                            and "Kegiatan" not in self.teks_p(p))
        diff = self.p_proto("kegiatan_diff", lambda p: "Kelompok Mahir" in self.teks_p(p))
        kosongkan_tc(tc)
        h = copy.deepcopy(head)
        set_rich(h, judul)
        tc.append(h)
        nid = new_num(self.doc, item.find(".//" + qn("w:numId")).get(qn("w:val")))
        for it in isi:
            if isinstance(it, dict) and "label" in it:
                p = copy.deepcopy(label)
                set_rich(p, it["label"])
            elif isinstance(it, dict) and "catatan" in it:
                p = copy.deepcopy(diff)
                set_rich(p, it["catatan"])
            else:
                p = copy.deepcopy(item)
                p.find(".//" + qn("w:numId")).set(qn("w:val"), nid)
                set_rich(p, it)
            tc.append(p)

    def tabel(self, header, rows, pengantar=None, kv=False):
        ncol = len(rows[0]) if rows else len(header)
        if kv:
            kind = "kv"
        else:
            kind = {2: "tabel2", 3: "tabel4", 4: "tabel4", 5: "tabel5"}.get(ncol, "tabel5")
        tr, tc = self.add_row(kind)
        inner = tc.find(W_TBL)
        trs = inner.findall(W_TR)
        if kv:
            h_proto, d_proto = None, copy.deepcopy(trs[0])
        else:
            h_proto, d_proto = copy.deepcopy(trs[0]), copy.deepcopy(trs[1])
        for t in trs:
            inner.remove(t)
        width = len(d_proto.findall(W_TC))
        if ncol < width:   # buang kolom berlebih
            grid = inner.find(qn("w:tblGrid"))
            for _ in range(width - ncol):
                for pr in (h_proto, d_proto):
                    if pr is not None:
                        cells = pr.findall(W_TC)
                        pr.remove(cells[-2])
                if grid is not None and len(grid) > ncol:
                    grid.remove(grid[-2])

        if ncol > width:   # tambah kolom: salin sel terakhir
            grid = inner.find(qn("w:tblGrid"))
            for _ in range(ncol - width):
                for pr in (h_proto, d_proto):
                    if pr is not None:
                        pr.append(copy.deepcopy(pr.findall(W_TC)[-1]))
                if grid is not None and len(grid):
                    grid.append(copy.deepcopy(grid[-1]))

        def isi(proto, vals):
            row = copy.deepcopy(proto)
            for cell, v in zip(row.findall(W_TC), vals):
                ps = paras(cell)
                for extra in ps[1:]:
                    cell.remove(extra)
                for npr in list(ps[0].iter(qn("w:numPr"))):
                    npr.getparent().remove(npr)
                lines = v if isinstance(v, list) else [v]
                set_rich(ps[0], str(lines[0]) if lines else "")
                for ln in lines[1:]:
                    p = copy.deepcopy(ps[0])
                    set_rich(p, str(ln))
                    cell.append(p)
            inner.append(row)

        if h_proto is not None and header:
            isi(h_proto, header)
        for r in rows:
            isi(d_proto, r)
        ps = paras(tc)
        if pengantar is not None and ps:
            set_rich(ps[0], pengantar)
        elif ps and kind == "tabel4":
            set_rich(ps[0], "")

    def lebar(self, persen):
        """Atur lebar kolom (persen) tabel dalam yang terakhir ditambahkan."""
        inner = self.tbl.findall(W_TR)[-1].find(W_TC).find(W_TBL)
        grid = inner.find(qn("w:tblGrid"))
        total = sum(int(float(g.get(qn("w:w")) or 0)) for g in grid) or 9000
        baru = [total * p // 100 for p in persen]
        for g, w in zip(grid, baru):
            g.set(qn("w:w"), str(w))
        for tr in inner.findall(W_TR):
            for tc, w in zip(tr.findall(W_TC), baru):
                tcw = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                if tcw is not None:
                    tcw.set(qn("w:w"), str(w))
                    tcw.set(qn("w:type"), "dxa")

    def teks(self, baris):
        tr, tc = self.add_row("teks")
        bold = self.p_proto("teks", lambda p: p.find(".//" + qn("w:b")) is not None and self.teks_p(p))
        plain = self.p_proto("teks", lambda p: p.find(".//" + qn("w:b")) is None and self.teks_p(p))
        h3 = self.p_proto("teks_h", lambda p: "LKM 1" in self.teks_p(p))
        kosongkan_tc(tc)
        for ln in baris:
            if ln.startswith("### "):
                p = copy.deepcopy(h3)
                set_rich(p, ln[4:])
            elif ln.startswith("**") and ln.endswith("**") and ln.count("**") == 2:
                p = copy.deepcopy(bold)
                set_rich(p, ln[2:-2])
            else:
                p = copy.deepcopy(plain)
                set_rich(p, ln)
            tc.append(p)

    # ------------------------------------------------------------ dokumen
    def cover_dan_judul(self, isi, sekolah):
        body = self.doc.element.body
        ganti = {
            "IPAS": isi["mapel_singkat"], "2026/2027": isi.get("tahun_pelajaran", "2026/2027"),
            "NAMA GURU": isi.get("guru") or "........................",
            "4 / Fase B": f"{isi['kelas_angka']} / Fase {isi['fase']}",
            "RENCANA PEMBELAJARAN MENDALAM IPAS": f"RENCANA PEMBELAJARAN MENDALAM {isi['mapel_singkat'].upper()}",
            "FASE B / KELAS 4C": f"FASE {isi['fase']} / KELAS {isi['kelas']}",
        }
        if isi.get("judul"):   # dokumen lepas (soal/LKM/rubrik) memakai judul sendiri
            j = isi["judul"] + ["", "", ""]
            ganti["RENCANA PEMBELAJARAN MENDALAM IPAS"] = j[0]
            ganti["FASE B / KELAS 4C"] = j[1] or f"FASE {isi['fase']} / KELAS {isi['kelas']}"
        if isi.get("tanpa_cover"):
            anak = list(body)
            batas = [i for i, el in enumerate(anak) if el.tag == W_P and el.find(".//" + qn("w:sectPr")) is not None]
            if len(batas) >= 2:
                for el in anak[: batas[0] + 1]:
                    body.remove(el)
        for p in body.findall(W_P):
            tx = self.teks_p(p).strip()
            if tx in ganti:
                ts = list(p.iter(W_T))
                ts[0].text = ganti[tx]
                for t in ts[1:]:
                    t.text = ""

    def run(self, isi, sekolah, out):
        self.cover_dan_judul(isi, sekolah)
        for b in isi["blok"]:
            t = b["tipe"]
            if t == "bagian" and b["teks"].strip().upper() in JUDUL_BAGIAN:
                b = dict(b, teks=JUDUL_BAGIAN[b["teks"].strip().upper()])
            if t == "identitas":
                kls = isi.get("kelas_angka", isi["kelas"])
                self.tabel([], [
                    ["**Nama Penyusun**", ": " + (isi.get("guru") or "........................")],
                    ["**Satuan Pendidikan**", ": " + sekolah["nama"]],
                    ["**Tahun Ajaran**", ": " + isi.get("tahun_pelajaran", "2026/2027")],
                    ["**Mata Pelajaran**", ": " + b.get("mapel_lengkap", isi["mapel_singkat"])],
                    ["**Jenjang/Kelas/Fase**", f": SD / {kls} / {isi['fase']}"],
                    ["**Bab/Topik Spesifik**", ": " + b.get("bab", "")],
                    ["**Alokasi Waktu**", ": " + b.get("alokasi", "")]], kv=True)
                continue
            if t == "rubrik":
                self.judul("subjudul_poin", b["judul"])
                if b.get("pengantar"):
                    self.paragraf(b["pengantar"])
                self.tabel(["No", b.get("kolom", "Indikator Penilaian"), "Skor 4", "Skor 3", "Skor 2", "Skor 1"],
                           [[str(i + 1)] + list(r) for i, r in enumerate(b["baris"])])
                maks = 4 * len(b["baris"])
                self.paragraf(f"**Skor maksimal: {maks}**")
                self.paragraf(f"Nilai = (Skor Perolehan : {maks}) × 100")
                continue
            if t == "kktp":
                self.judul("subjudul_poin", "Kriteria Ketercapaian Tujuan Pembelajaran (KKTP)")
                level = [("81–100", "Sangat Baik", "**Pengayaan**"), ("71–80", "Baik", "**Pengayaan**"),
                         ("50–70", "Cukup", "**Remedial**"), ("0–49", "Perlu Bimbingan", "**Remedial**")]
                if len(b["kegiatan"]) != 4:
                    sys.exit("kktp butuh 4 kegiatan (Sangat Baik, Baik, Cukup, Perlu Bimbingan)")
                self.tabel(["Rentang Nilai", "Kategori", "Tindak Lanjut", "Kegiatan Pembelajaran"],
                           [list(v) + [k] for v, k in zip(level, b["kegiatan"])])
                self.lebar([15, 18, 17, 50])
                continue
            if t == "rekap_nilai":
                self.judul("subjudul_poin", "Lembar Rekapitulasi Penilaian Murid")
                self.tabel(["No", "Nama Murid", "Pengetahuan", "Keterampilan", "Sikap", "Nilai Akhir"],
                           [[str(i + 1), "", "", "", "", ""] for i in range(int(b.get("murid", 30)))])
                self.paragraf("Nilai Akhir = (P + K + S) : 3")
                self.paragraf("P = Nilai Pengetahuan, K = Nilai Keterampilan, S = Nilai Sikap")
                continue
            if t == "daftar_nilai":
                n = int(b.get("pertemuan", 3))
                self.judul("subjudul_poin", "Daftar Nilai Asesmen Diagnostik (Pertemuan 1)")
                self.tabel(["No", "Nama Murid", "Kesiapan Belajar (Non-Kognitif)", "Hasil Diagnostik Kognitif", "Kelompok Awal"],
                           [[str(i + 1), "", "", "", ""] for i in range(int(b.get("murid", 30)))])
                for k in range(0, n, 3):
                    kol = [f"P{j + 1}" for j in range(k, min(k + 3, n))]
                    rentang = f"Pertemuan {k + 1}–{min(k + 3, n)}" if n > 1 else "Pertemuan 1"
                    self.judul("subjudul_poin", f"Daftar Nilai Asesmen Formatif ({rentang})")
                    self.tabel(["No", "Nama Murid"] + kol,
                               [[str(i + 1), ""] + [""] * len(kol) for i in range(int(b.get("murid", 30)))])
                self.judul("subjudul_poin", f"Daftar Nilai Asesmen Sumatif ({b.get('sumatif', 'Pertemuan ' + str(n))})")
                self.tabel(["No", "Nama Murid", "Nilai", "Tindak Lanjut"],
                           [[str(i + 1), "", "", ""] for i in range(int(b.get("murid", 30)))])
                continue
            if t == "kegiatan":
                isi_k = list(b["isi"])
                j = b["judul"].lower()
                if j.startswith("kegiatan awal") and not (isi_k and isinstance(isi_k[0], str) and "salam" in isi_k[0].lower()):
                    isi_k.insert(0, SALAM)
                if j.startswith("kegiatan penutup") and not (isi_k and isinstance(isi_k[-1], str) and "kafaratul" in isi_k[-1].lower()):
                    isi_k.append(DOA)
                b = dict(b, isi=isi_k)
            if t == "tabel" and b.get("header") and b["header"][:2] == ["P", "Media"] and not b.get("pengantar"):
                b = dict(b, pengantar="Guru menonton video terlebih dahulu sebelum ditayangkan untuk memastikan isinya sesuai dengan kegiatan.")
            if t in ("bagian_utama", "bagian", "pertemuan", "subjudul", "subjudul_poin"):
                self.judul(t, b["teks"])
            elif t == "paragraf":
                self.paragraf(b["teks"])
            elif t in ("daftar", "poin", "poin_tebal"):
                self.daftar(b["butir"], t)
            elif t == "kegiatan":
                self.kegiatan(b["judul"], b["isi"])
            elif t == "tabel":
                rows = b.get("baris") or []
                if b.get("baris_kosong"):
                    ncol = len(b["header"])
                    rows = rows + [[str(i + 1)] + [""] * (ncol - 1) for i in range(b["baris_kosong"])]
                self.tabel(b.get("header") or [], rows, b.get("pengantar"), kv=b.get("kv", False))
            elif t == "teks":
                self.teks(b["baris"])
            else:
                sys.exit(f"Tipe blok tidak dikenal: {t}")
        tbl = docx.table.Table(self.ttd_tbl, self.doc._body)
        isi_ttd(tbl, sekolah, isi, isi.get("tanggal_ttd") or "....................")
        hapus_paraid(self.doc)
        self.doc.save(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--isi", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    isi = json.load(open(a.isi, encoding="utf-8"))
    isi.setdefault("kelas_angka", re.sub(r"\D", "", isi["kelas"]) or isi["kelas"])
    sid = isi.get("sekolah", "sdit1")
    sekolah = muat_sekolah(sid)
    tpl, catatan = cari_template(sid, "rpm.docx")
    RPM(tpl).run(isi, sekolah, a.out)
    print(json.dumps({"file": a.out, "catatan": catatan}, ensure_ascii=False))


if __name__ == "__main__":
    main()
