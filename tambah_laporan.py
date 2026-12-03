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

def clean_label(x):
    return re.sub(r"^[\u22c8\u1d25\u2022\-\s]+", "", str(x or "")).strip()


def is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def parse_peng(ws):
    """Rincian pengeluaran (Ren. Peng / Riil Peng): daftar kelompok beserta item dan totalnya."""
    groups, cur = [], None
    for r in range(8, 44):
        a, b = ws.cell(r, 1).value, clean_label(ws.cell(r, 2).value)
        c, d, e, f = [ws.cell(r, k).value for k in (3, 4, 5, 6)]
        if b.upper() == "JUMLAH":
            continue
        if is_num(a) and b:
            cur = {"no": int(a), "nama": b, "items": [], "tot": round(float(f), 2) if is_num(f) else 0}
            groups.append(cur)
            if is_num(e) and e:
                cur["items"].append([b, c if is_num(c) else None, d if is_num(d) else None, round(float(e), 2)])
        elif cur is not None and b:
            if is_num(e) and e:
                cur["items"].append([b, c if is_num(c) else None, d if is_num(d) else None, round(float(e), 2)])
        elif cur is not None and not b and is_num(f):
            cur["tot"] = round(float(f), 2)
    return groups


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
    if all(n in wb.sheetnames for n in ("Rencana R-L", "Ren. Peng", "Riil Peng")):
        rr = wb["Rencana R-L"]
        try:
            wf = load_workbook(path, read_only=True, data_only=False)
            link = str(wf["Rencana R-L"]["D9"].value).replace(" ", "") == "=C9"
        except Exception:
            link = False
        g27, g26 = parse_peng(wb["Ren. Peng"]), parse_peng(wb["Riil Peng"])
        P["rapb"] = {
            "rl": {"jasa27_link": link, "jasa27": num(rr, "D9"), "lain27": num(rr, "D10"), "atk27": num(rr, "D14"),
                   "tak27": num(rr, "D15"), "beban27": num(rr, "D16"), "pajak27": num(rr, "D19"),
                   "jasa26p": num(rr, "E9"), "lain26p": num(rr, "E10"), "atk26p": num(rr, "E14"),
                   "tak26p": num(rr, "E15"), "beban26p": num(rr, "E16"), "pajak26p": num(rr, "E19")},
            "rinci": g27,
            "riil": {str(x["no"]): x["tot"] for x in g26},
            "tot27": num(wb["Ren. Peng"], "F43"), "totriil": num(wb["Riil Peng"], "F43"),
        }
    if "Pemb. SHU" in wb.sheetnames:
        pb = wb["Pemb. SHU"]
        P["shu_bagi"] = [[str(pb.cell(r, 2).value).strip(), num(pb, f"C{r}"), num(pb, f"E{r}")]
                         for r in range(7, 14) if pb.cell(r, 2).value]
    if "SPJ SHU" in wb.sheetnames:
        sp = wb["SPJ SHU"]
        sv = lambda c: re.sub(r"\s+", " ", str(sp[c].value or "")).strip()
        P["ttd"] = {"mengetahui": sv("E177"), "ketua_j": sv("E178"), "ketua": sv("E181"),
                    "tgl": sv("AE177"), "bend_j": sv("AE178"), "bend": sv("AE181")}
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
    "rekon.total": "Saldo kas dan bank riil (rekonsiliasi)",
    "rapb.beban27": "Rencana pengeluaran tahun depan (RAPB)", "rapb.pajak27": "Rencana pajak tahun depan",
    "rapb.jasa27": "Rencana jasa simpan pinjam tahun depan", "rapb.totriil": "Total pengeluaran riil (Riil Peng)",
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
    if P.get("rapb"):
        o["rapb.beban27"] = P["rapb"]["rl"]["beban27"]
        o["rapb.pajak27"] = P["rapb"]["rl"]["pajak27"]
        if not P["rapb"]["rl"]["jasa27_link"]:
            o["rapb.jasa27"] = P["rapb"]["rl"]["jasa27"]
        o["rapb.totriil"] = P["rapb"]["totriil"]
    if P.get("rekon"):
        o["rekon.total"] = round(sum(v[1] for v in P["rekon"]["akun"]), 2)
    if P.get("shu_bagi"):
        o["shu.pct"] = "/".join(f"{v[1]:g}" for v in P["shu_bagi"])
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
        if isinstance(o, str) or isinstance(n, str):
            if o is None:
                L.append(["baru", f"Persentase pembagian SHU: {n}"])
            elif n is None:
                L.append(["hapus", "Persentase pembagian SHU tidak ada lagi"])
            elif o != n:
                L.append(["ubah", f"Persentase pembagian SHU: {o} \u2192 {n}"])
            continue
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

TEMPLATE_KAS = """# REKONSILIASI KAS  (diisi bendahara)
# Isi saldo kas dan bank yang SEBENARNYA pada tanggal laporan, simpan, lalu jalankan jalankan_laporan.bat.
# Baris yang diawali tanda # diabaikan. Hapus tanda # di depan baris yang ingin dipakai.
#
# 1) Tanggal saldo (hari-bulan-tahun):
# tanggal = 31-12-2026
#
# 2) Saldo riil. Awali nama dengan kata "kas" atau "bank". Titik pemisah ribuan boleh dipakai.
# kas tunai = 2.500.000
# bank BRI = 350.000.000
# bank BSI = 12.000.000
#
# 3) Opsional, selisih yang sudah diketahui penyebabnya:
#    awali dengan + : sudah tercatat di laporan tetapi belum ada di saldo riil
#                     (mis. setoran dalam perjalanan, uang masih di kolektor)
#    awali dengan - : sudah tercatat keluar di laporan tetapi belum keluar dari saldo riil
#                     (mis. cek atau transfer beredar)
# + setoran dalam perjalanan = 1.000.000
# - cek beredar = 500.000
"""


def parse_angka(s):
    s = s.strip().lower().replace("rp", "").replace(" ", "")
    if not s:
        raise ValueError("angka kosong")
    neg = s.startswith("-") or (s.startswith("(") and s.endswith(")"))
    s = s.strip("()-")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", "") if re.fullmatch(r"\d{1,3}(,\d{3})+", s) else s.replace(",", ".")
    elif "." in s and re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        v = float(s)
    except ValueError:
        raise ValueError("bukan angka")
    return -v if neg else v


def parse_tanggal(s):
    s = s.strip()
    for f in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(s, f).strftime("%Y-%m-%d")
        except ValueError:
            pass
    raise ValueError(f"tanggal tidak dikenali: {s}")


def read_rekon(path):
    """Baca rekonsiliasi_kas.txt. Hasil: (dict atau None, daftar pesan)."""
    msgs, tgl, akun, tambah, kurang = [], "", [], [], []
    for no, raw in enumerate(open(path, encoding="utf-8-sig").read().splitlines(), 1):
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if "=" not in line:
            msgs.append(f"baris {no} diabaikan (tidak ada tanda =): {line[:50]}")
            continue
        left, right = [x.strip() for x in line.split("=", 1)]
        try:
            low = left.lower()
            if low == "tanggal":
                tgl = parse_tanggal(right)
            elif low.startswith("kas") or low.startswith("bank"):
                akun.append([left, round(parse_angka(right), 2)])
            elif left.startswith("+"):
                tambah.append([left[1:].strip() or "Penyesuaian", round(parse_angka(right), 2)])
            elif left.startswith("-"):
                kurang.append([left[1:].strip() or "Penyesuaian", round(parse_angka(right), 2)])
            else:
                msgs.append(f"baris {no} diabaikan (nama harus diawali kas, bank, + atau -): {left[:40]}")
        except ValueError as e:
            msgs.append(f"baris {no} diabaikan ({e}): {line[:50]}")
    if not akun:
        return None, msgs + ["belum ada baris saldo kas/bank yang diisi"]
    if not tgl:
        msgs.append("tanggal belum diisi (baris 'tanggal = 31-12-2026')")
    return {"tgl": tgl, "akun": akun, "tambah": tambah, "kurang": kurang}, msgs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsm", help="file Excel laporan tahunan, mis. 2026.xlsm")
    ap.add_argument("--data", default="data.js")
    ap.add_argument("--admin-pass", help="kata sandi admin (kalau kosong, akan ditanya)")
    ap.add_argument("--kas", help="file saldo kas/bank riil (default: rekonsiliasi_kas.txt di folder data.js)")
    ap.add_argument("--json", help="hanya tulis JSON hasil ekstraksi ke file ini (tanpa enkripsi), untuk dicek")
    a = ap.parse_args()

    P = build_lap(a.xlsm)
    kas_path = a.kas or os.path.join(os.path.dirname(os.path.abspath(a.data)), "rekonsiliasi_kas.txt")
    if os.path.exists(kas_path):
        rk, pesan = read_rekon(kas_path)
        for m in pesan:
            print("  rekonsiliasi_kas.txt:", m)
        if rk:
            P["rekon"] = rk
            tg = datetime.strptime(rk["tgl"], "%Y-%m-%d").strftime("%d-%m-%Y") if rk["tgl"] else "(tanggal belum diisi)"
            print(f"Rekonsiliasi kas: saldo riil {rp(sum(v[1] for v in rk['akun']))} per {tg}"
                  f" dari {len(rk['akun'])} akun.")
        else:
            print("Rekonsiliasi kas dilewati (file belum diisi).")
    elif not a.json:
        open(kas_path, "w", encoding="utf-8").write(TEMPLATE_KAS)
        print("Dibuat contoh rekonsiliasi_kas.txt. Isi saldo kas/bank yang sebenarnya di file itu untuk memakai fitur Rekonsiliasi Kas.")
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
