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

RIWAYAT UPDATE:
  Setiap skrip ini dijalankan, dicatat satu entri riwayat (waktu, file Excel, dan APA yang berubah
  dibanding update sebelumnya: anggota baru/hilang, data anggota yang berubah, total per bulan,
  angka-angka dari Excel). Riwayat disimpan terenkripsi (kata sandi admin) di data.js dan tampil di
  menu "Riwayat Update" pada mode admin. Update pertama hanya mencatat keadaan awal.
"""
import argparse, base64, getpass, hashlib, json, os, re, shutil, sys, zipfile
from datetime import datetime, timedelta, timezone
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

BL = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
      "September", "Oktober", "November", "Desember"]
WIB = timezone(timedelta(hours=7))
FLABEL = ["Simpanan wajib (setoran)", "Simpanan sukarela (setoran)", "Simpanan sukarela (penarikan)",
          "Simpanan khusus", "Angsuran pinjaman", "Pinjaman baru", "Jasa pinjaman", "Jasa sebrak"]
LABEL = {
    "xl.kas": "Kas (Excel)", "xl.psp": "Piutang simpan pinjam (Excel)", "xl.pokok": "Simpanan pokok (Excel)",
    "xl.wajib": "Simpanan wajib (Excel)", "xl.sukarela": "Simpanan sukarela (Excel)",
    "xl.khusus": "Simpanan khusus (Excel)", "xl.jasa": "Jasa simpan pinjam (Excel)", "xl.shu": "SHU (Excel)",
    "xl.total": "Total aset (Excel)", "xl.arus": "Saldo akhir Arus Kas (Excel)",
    "akhir_x.ptoko": "Piutang toko", "akhir_x.itoko": "Investasi toko", "akhir_x.brankas": "Brankas",
    "akhir_x.akum": "Akumulasi penyusutan brankas", "akhir_x.dpend": "Dana pendidikan",
    "akhir_x.dsos": "Dana sosial", "akhir_x.dhib": "Dana hibah", "akhir_x.cad": "Cadangan",
    "akhir_x.byd": "Beban yang masih harus dibayar",
    "rl.lain": "Pendapatan lain-lain", "rl.atk": "ATK", "rl.tak": "Beban piutang tak tertagih",
    "rl.beban": "Pengeluaran tahun berjalan", "rl.pajak": "Pajak",
}


def rp(x):
    x = int(round(float(x)))
    return ("-" if x < 0 else "") + "Rp" + f"{abs(x):,}".replace(",", ".")


def delta(old, new):
    d = new - old
    sign = "+" if d >= 0 else "\u2212"
    return f"({sign}{rp(abs(d))})"


def flat(P):
    o = {"tahun": P["tahun"]}
    for g in ("akhir_x", "rl", "xl"):
        for k, v in P.get(g, {}).items():
            o[f"{g}.{k}"] = v
    for g in ("rl", "nr"):
        for k, v in P.get("lalu", {}).get(g, {}).items():
            o[f"lalu.{g}.{k}"] = v
    return o


def label_of(path):
    if path in LABEL:
        return LABEL[path]
    if path.startswith("lalu."):
        return "Pembanding tahun lalu \u00b7 " + path.split(".", 1)[1]
    return path


def digest(x):
    s = json.dumps(x, sort_keys=True, separators=(",", ":"), ensure_ascii=False)
    return hashlib.md5(s.encode()).hexdigest()[:6]


def snapshot(members, P):
    ag = [[0.0] * 8 for _ in range(12)]
    mem = {}
    for no, d in members.items():
        m = d.get("m") or []
        dig = digest(d.get("b"))
        for i in range(12):
            row = m[i] if i < len(m) else None
            dig += digest(row)
            if row:
                for j in range(8):
                    if len(row) > j + 1 and isinstance(row[j + 1], (int, float)):
                        ag[i][j] += row[j + 1]
        mem[no] = [d.get("nm", ""), dig]
    ag = [[round(v, 2) for v in r] for r in ag]
    return {"n": len(members), "ag": ag, "mem": mem, "k": flat(P)}


def last_month(snap):
    last = -1
    for i, r in enumerate(snap["ag"]):
        if any(abs(v) > 0.001 for v in r):
            last = i
    return last


def nm_list(items, maxn=10):
    shown = [f"no {no} \u2013 {nm}" if nm else f"no {no}" for no, nm in items[:maxn]]
    more = len(items) - maxn
    return ", ".join(shown) + (f", dan {more} lainnya" if more > 0 else "")


def make_diff(prev, cur):
    L = []
    if prev["n"] != cur["n"]:
        L.append(["ubah", f"Jumlah anggota terbaca: {prev['n']} \u2192 {cur['n']}"])
    pm, cm = prev["mem"], cur["mem"]
    baru = sorted([(n, cm[n][0]) for n in cm if n not in pm], key=lambda x: int(x[0]) if x[0].isdigit() else 0)
    hilang = sorted([(n, pm[n][0]) for n in pm if n not in cm], key=lambda x: int(x[0]) if x[0].isdigit() else 0)
    if baru:
        L.append(["baru", f"Anggota baru ({len(baru)}): " + nm_list(baru)])
    if hilang:
        L.append(["hapus", f"Anggota tidak lagi terbaca ({len(hilang)}): " + nm_list(hilang)])
    ubah, bulan = [], set()
    for n in cm:
        if n in pm and pm[n][1] != cm[n][1]:
            a, b = pm[n][1], cm[n][1]
            ms = [i for i in range(12) if a[6 + 6 * i:12 + 6 * i] != b[6 + 6 * i:12 + 6 * i]]
            bulan.update(ms)
            ubah.append((n, cm[n][0], ms, a[:6] != b[:6]))
    if ubah:
        ubah.sort(key=lambda x: int(x[0]) if x[0].isdigit() else 0)
        bl = ", ".join(BL[i] for i in sorted(bulan)) or "saldo awal"
        L.append(["ubah", f"Data {len(ubah)} anggota berubah (bulan: {bl}): " + nm_list([(n, nm) for n, nm, _, _ in ubah])])
        if any(x[3] for x in ubah):
            L.append(["ubah", f"Saldo awal berubah pada {sum(1 for x in ubah if x[3])} anggota"])
    lines, extra = [], 0
    for i in range(12):
        for j in range(8):
            o, n = prev["ag"][i][j], cur["ag"][i][j]
            if abs(o - n) > 0.5:
                if len(lines) < 24:
                    lines.append(["ubah", f"{BL[i]} \u2013 total {FLABEL[j].lower()}: {rp(o)} \u2192 {rp(n)} {delta(o, n)}"])
                else:
                    extra += 1
    L += lines
    if extra:
        L.append(["info", f"Dan {extra} perubahan total bulanan lainnya"])
    lp, lc = last_month(prev), last_month(cur)
    if lp != lc:
        f = lambda i: BL[i] if i >= 0 else "-"
        L.append(["ubah", f"Bulan data terakhir yang terisi: {f(lp)} \u2192 {f(lc)}"])
    pk, ck = prev["k"], cur["k"]
    for k in list(ck) + [k for k in pk if k not in ck]:
        o, n = pk.get(k), ck.get(k)
        if o is None:
            L.append(["baru", f"{label_of(k)}: {rp(n)}"] if k != "tahun" else ["ubah", f"Tahun laporan: {n}"])
        elif n is None:
            L.append(["hapus", f"{label_of(k)} tidak ada lagi"])
        elif k == "tahun":
            if o != n:
                L.append(["ubah", f"Tahun laporan: {o} \u2192 {n}"])
        elif abs(o - n) > 0.5:
            L.append(["ubah", f"{label_of(k)}: {rp(o)} \u2192 {rp(n)} {delta(o, n)}"])
    if not L:
        L.append(["info", "Tidak ada perubahan data dibanding update sebelumnya."])
    return L


def excel_saved(path):
    try:
        x = zipfile.ZipFile(path).read("docProps/core.xml").decode("utf-8", "ignore")
        m = re.search(r"<dcterms:modified[^>]*>([^<]+)</dcterms:modified>", x)
        d = datetime.fromisoformat(m.group(1).replace("Z", "+00:00"))
        return d.astimezone(WIB).strftime("%Y-%m-%dT%H:%M:%S+07:00")
    except Exception:
        return ""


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

    dump = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    enc = lambda o: (lambda iv: {"i": b64e(iv), "c": b64e(AESGCM(key).encrypt(iv, dump(o).encode(), None))})(os.urandom(12))

    # --- riwayat: baca keadaan data anggota (salinan admin) dan bandingkan dengan update sebelumnya
    members, tanpa = {}, 0
    md = re.search(r"^const DB=(\{.*\});$", txt, re.M)
    if md:
        for no, r in json.loads(md.group(1)).items():
            if "ai" in r and "ac" in r:
                try:
                    members[no] = json.loads(AESGCM(key).decrypt(b64d(r["ai"]), b64d(r["ac"]), None).decode())
                except Exception:
                    tanpa += 1
            else:
                tanpa += 1
    cur = snapshot(members, P)
    rw = {"v": 1, "e": [], "snap": None}
    mr = re.search(r"^const RWY=(\{.*\});$", txt, re.M)
    if mr:
        try:
            b = json.loads(mr.group(1))
            rw = json.loads(AESGCM(key).decrypt(b64d(b["i"]), b64d(b["c"]), None).decode())
        except Exception:
            print("PERINGATAN: riwayat lama tidak bisa dibuka (kata sandi admin berbeda). Riwayat dimulai baru.")
    prev = rw.get("snap")
    if prev:
        d = make_diff(prev, cur)
    else:
        d = [["info", "Pencatatan awal: riwayat dimulai dari sini. Update berikutnya dibandingkan dengan keadaan ini."],
             ["info", f"{cur['n']} anggota terbaca, bulan data terakhir yang terisi: {BL[last_month(cur)] if last_month(cur) >= 0 else '-'}"]]
    if tanpa:
        d.append(["info", f"{tanpa} anggota tidak punya salinan admin yang bisa dibuka (jalankan tambah_admin.py bila perlu)"])
    now = datetime.now(WIB).strftime("%Y-%m-%dT%H:%M:%S+07:00")
    entry = {"t": now, "f": os.path.basename(a.xlsm), "xm": excel_saved(a.xlsm), "n": cur["n"], "bl": last_month(cur), "d": d}
    rw = {"v": 1, "e": (rw.get("e") or [])[-29:] + [entry], "snap": cur}

    lap = "const LAP=" + dump(enc(P)) + ";"
    rwy = "const RWY=" + dump(enc(rw)) + ";"
    txt = re.sub(r"^const (LAP|RWY)=.*;\n?", "", txt, flags=re.M).rstrip("\n") + "\n" + lap + "\n" + rwy + "\n"
    shutil.copyfile(a.data, a.data + ".bak")
    open(a.data, "w", encoding="utf-8").write(txt)
    x = P["xl"]
    print(f"Selesai. Laporan tahun {P['tahun']} disimpan (terenkripsi) di {a.data}.")
    print(f"Angka Excel sebagai pembanding: SHU {x['shu']:,.0f} | Kas {x['kas']:,.0f} | Total aset {x['total']:,.0f}")
    print(f"Riwayat update dicatat ({len(rw['e'])} entri). Ringkasan perubahan kali ini:")
    for jenis, s in d:
        print("  -", s)
    print("Cadangan lama:", a.data + ".bak")

if __name__ == "__main__":
    main()
