#!/usr/bin/env python3
"""ALAT ADMIN: buat template sekolah baru dari template sdit1 dengan kop (dan cover RPM) lain.

  python3 ganti_kop.py --ke sdit2 --kop kop_sdit2.png [--cover cover_rpm_sdit2.png]

Gambar diubah ukurannya agar sama dengan gambar lama, sehingga tata letak tidak berubah.
"""
import argparse, io, os, shutil, zipfile
from PIL import Image

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# file -> {nama media: jenis}
PETA = {
    "prota.docx": {"word/media/image1.png": "kop"},
    "rpm.docx": {"word/media/image1.png": "kop", "word/media/image2.png": "cover"},
    "prosem.xlsx": {"xl/media/image1.png": "kop"},
    "atp.docx": {},
}


def ganti(src, dst, peta, gambar):
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        jenis = peta.get(item.filename)
        if jenis and gambar.get(jenis):
            lama = Image.open(io.BytesIO(data))
            baru = Image.open(gambar[jenis]).convert("RGBA").resize(lama.size, Image.LANCZOS)
            buf = io.BytesIO()
            baru.save(buf, "PNG")
            data = buf.getvalue()
        zout.writestr(item, data)
    zout.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ke", required=True)
    ap.add_argument("--kop", required=True)
    ap.add_argument("--cover")
    a = ap.parse_args()
    src_dir = os.path.join(BASE, "template", "sdit1")
    dst_dir = os.path.join(BASE, "template", a.ke)
    os.makedirs(dst_dir, exist_ok=True)
    gambar = {"kop": a.kop, "cover": a.cover}
    for nama, peta in PETA.items():
        src, dst = os.path.join(src_dir, nama), os.path.join(dst_dir, nama)
        if peta:
            ganti(src, dst, peta, gambar)
        else:
            shutil.copy(src, dst)
        print("dibuat:", dst)
    if not a.cover:
        print("PERINGATAN: cover RPM masih memakai gambar SDIT 1 (tulisan nama sekolah ada di gambar).")


if __name__ == "__main__":
    main()
