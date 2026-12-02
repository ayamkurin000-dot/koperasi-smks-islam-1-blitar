#!/usr/bin/env python3
"""
Tambah data LAPORAN KEUANGAN (Neraca + Rugi-Laba) ke data.js, khusus admin.

Sumber: file Excel laporan tahunan (mis. 2026.xlsm), sheet 'N Lajur', 'KOMPARATIF', 'Rugi-Laba'.
Yang diambil hanya angka tingkat koperasi (neraca awal, dana-dana, biaya, pajak, pembanding tahun lalu)
dan angka Excel untuk pemeriksaan silang. Angka yang berasal dari data anggota (simpanan, pinjaman,
jasa) TIDAK diambil dari Excel: dihitung langsung oleh aplikasi dari data anggota.

Cara pakai (di komputer pengurus):
  pip install cryptography openpyxl
  python3 tambah_laporan.py 2026.xlsm
  (diminta kata sandi admin yang SAMA dengan yang dipakai tambah_admin.py)

PENTING:
  - Jalankan SETELAH tambah_admin.py (tambah_admin.py membuat kunci admin baru dan menghapus blok LAP lama).
  - Simpan dulu file Excel di Excel agar semua rumus sudah terhitung (skrip membaca nilai hasil hitung).
  - Jangan upload file Excel ke GitHub. Yang diupload hanya data.js hasilnya (terenkripsi).
"""
import argparse, base64, getpass, hashlib, json, os, re, shutil, sys
from openpyxl import load_workbook

ITER = 200000
b64e = lambda b: base64.b64encode(b).decode()
b64d = lambda s: base64.b64decode(s)


def num(ws, cell):
    x = ws[cell].value
    if x is None or isinstance(x, str):
        return 0
    return round(float(x), 2)


def build_lap(path):
    wb = load_workbook(path, data_only=True, keep_vba=False)
    for n in ("N Lajur", "KOMPARATIF", "Rugi-Laba"):
        if n not in wb.sheetnames:
            sys.exit(f"Sheet '{n}' tidak ada di {path}")
    nl, kp, rl = wb["N Lajur"], wb["KOMPARATIF"], wb["Rugi-Laba"]
    m = re.search(r"(\d{4})", str(rl["A5"].value or ""))
    tahun = int(m.group(1)) if m else 0
    if not tahun:
        sys.exit("Tahun tidak terbaca dari Rugi-Laba!A5")
    P = {
        "v": 1,
        "tahun": tahun,
        # angka tingkat koperasi per akhir tahun berjalan (tidak berasal dari data anggota)
        "akhir_x": {
            "ptoko": num(nl, "O9"), "itoko": num(nl, "O10"), "brankas": num(nl, "O11"),
            "akum": num(nl, "P12"), "dpend": num(nl, "P17"), "dsos": num(nl, "P18"),
            "dhib": num(nl, "P19"), "cad": num(nl, "P23"), "byd": num(nl, "P33"),
        },
        # rugi-laba tahun berjalan: bagian non-anggota
        "rl": {
            "lain": num(rl, "C11"), "atk": num(rl, "C15"), "tak": num(rl, "C16"),
            "beban": num(rl, "C17"), "pajak": num(rl, "C19"),
        },
        # pembanding tahun lalu
        "lalu": {
            "rl": {"jasa": num(rl, "D10"), "lain": num(rl, "D11"), "atk": num(rl, "D15"),
                   "tak": num(rl, "D16"), "beban": num(rl, "D17"), "pajak": num(rl, "D19"),
                   "shu": num(rl, "D21")},
            "nr": {"kas": num(kp, "C10"), "psp": num(kp, "C11"), "itoko": num(kp, "C12"),
                   "ptoko": num(kp, "C13"), "brankas": num(kp, "C18"), "akum": num(kp, "C19"),
                   "dpend": num(kp, "F10"), "dsos": num(kp, "F11"), "sukarela": num(kp, "F12"),
                   "byd": num(kp, "F13"), "pokok": num(kp, "F23"), "wajib": num(kp, "F24"),
                   "khusus": num(kp, "F25"), "hibah": num(kp, "F26"), "cad": num(kp, "F27"),
                   "shu": num(kp, "F28")},
        },
        # angka Excel untuk pemeriksaan silang dengan hitungan aplikasi
        "xl": {"kas": num(nl, "O7"), "psp": num(nl, "O8"), "pokok": num(nl, "P21"),
               "wajib": num(nl, "P22"), "sukarela": num(nl, "P15"), "khusus": num(nl, "P20"),
               "jasa": num(nl, "N26"), "shu": num(rl, "C21"), "total": num(kp, "B31")},
    }
    if "Arus Kas" in wb.sheetnames:
        P["xl"]["arus"] = num(wb["Arus Kas"], "D41")  # saldo akhir kas menurut sheet Arus Kas
    return P


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsm", help="file Excel laporan tahunan, mis. 2026.xlsm")
    ap.add_argument("--data", default="data.js")
    ap.add_argument("--admin-pass", help="kata sandi admin (kalau kosong, akan ditanya)")
    ap.add_argument("--json", help="hanya tulis JSON hasil ekstraksi ke file ini (tanpa enkripsi), untuk dicek")
    a = ap.parse_args()

    P = build_lap(a.xlsm)
    if a.json:
        json.dump(P, open(a.json, "w"), indent=1, ensure_ascii=False)
        print("JSON ditulis ke", a.json)
        return

    from cryptography.hazmat.primitives.ciphers.aead import AESGCM

    txt = open(a.data, encoding="utf-8").read()
    m = re.search(r"^const ADM=(\{.*\});$", txt, re.M)
    if not m:
        sys.exit("const ADM tidak ada di data.js. Jalankan tambah_admin.py dulu.")
    adm = json.loads(m.group(1))
    pw = a.admin_pass or getpass.getpass("Kata sandi admin: ")
    key = hashlib.pbkdf2_hmac("sha256", (pw + ":ADMIN").encode(), b64d(adm["s"]), ITER, 32)
    try:
        AESGCM(key).decrypt(b64d(adm["i"]), b64d(adm["c"]), None)
    except Exception:
        sys.exit("Kata sandi admin salah (tidak cocok dengan ADM di data.js).")

    iv = os.urandom(12)
    ct = AESGCM(key).encrypt(iv, json.dumps(P, ensure_ascii=False, separators=(",", ":")).encode(), None)
    line = "const LAP=" + json.dumps({"i": b64e(iv), "c": b64e(ct)}, separators=(",", ":")) + ";"
    txt = re.sub(r"^const LAP=.*;\n?", "", txt, flags=re.M).rstrip("\n") + "\n" + line + "\n"
    shutil.copyfile(a.data, a.data + ".bak")
    open(a.data, "w", encoding="utf-8").write(txt)
    x = P["xl"]
    print(f"Selesai. Laporan tahun {P['tahun']} disimpan (terenkripsi) di {a.data}.")
    print(f"Angka Excel sebagai pembanding: SHU {x['shu']:,.0f} | Kas {x['kas']:,.0f} | Total aset {x['total']:,.0f}")
    print("Cadangan lama:", a.data + ".bak")


if __name__ == "__main__":
    main()
