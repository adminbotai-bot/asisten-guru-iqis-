#!/usr/bin/env python3
"""Baca data tersembunyi dari file Excel HE atau PROSEM buatan skill.

  python3 baca_data.py HE_IPAS_5A.xlsx --kunci he --out he.json
  python3 baca_data.py PROSEM_IPAS_5A.xlsx --kunci pembagian --out pembagian.json
  python3 baca_data.py PROSEM_IPAS_5A.xlsx --kunci spec --out spec.json
Tanpa --kunci: daftar kunci yang ada.
"""
import argparse, json, sys
import openpyxl


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--kunci")
    ap.add_argument("--out")
    a = ap.parse_args()
    wb = openpyxl.load_workbook(a.xlsx)
    if "_data" not in wb.sheetnames:
        sys.exit("DATA_TIDAK_ADA: file ini tidak berisi data skill (bukan buatan Asisten Guru, atau versi lama).")
    ws = wb["_data"]
    isi = {}
    for row in ws.iter_rows(values_only=True):
        if row and row[0]:
            isi[row[0]] = "".join(str(x) for x in row[1:] if x)
    if not a.kunci:
        print(json.dumps(sorted(isi), ensure_ascii=False))
        return
    if a.kunci not in isi:
        sys.exit(f"KUNCI_TIDAK_ADA: {a.kunci}. Tersedia: {', '.join(sorted(isi))}")
    data = json.loads(isi[a.kunci])
    if a.out:
        json.dump(data, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print(json.dumps({"file": a.out}))
    else:
        print(json.dumps(data, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
