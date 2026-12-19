#!/usr/bin/env python3
"""Agen penyusun Laporan Mingguan HSE.

Sumber data (hanya dua ini):
  1. Google Sheet inspeksi  (Bahaya Tersembunyi & Pelanggaran 6S)
  2. Google Sheet pelatihan (Induksi, Safety Talk, In-house Training, Drill)

Pemakaian:
  python3 generate_report.py                          # default: Jumat minggu lalu - Kamis minggu ini
  python3 generate_report.py --start 2026-10-30 --end 2026-11-05
  python3 generate_report.py --use-cache              # pakai data unduhan sebelumnya (lebih cepat)
  python3 generate_report.py --outdir /path/lain

Semua file (cache, hasil) berada di folder script ini.
"""
import argparse
import io
import re
import sys
import threading
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import requests
from PIL import Image, UnidentifiedImageError
from requests.adapters import HTTPAdapter

BASE = Path(__file__).resolve().parent
CACHE = BASE / "cache"
PHOTO_CACHE = CACHE / "photos"
TEMPLATE = BASE / "HSE周报 2026年10月16日22日 (Weekly Report HSE, 16-22 October 2026).xlsx"

INSPECTION_ID = "1vJVOkzRPLIuAWntBHyTFFR4b_95qUggZqVzUYA85R5I"
INSPECTION_GID = "0"
TRAINING_ID = "1mglnfdiGn4-mShHS_RO4ul3q7C6bshkJCEPbAc23tL8"
TRAINING_GID = "1399125371"

MONTHS_EN = ["January", "February", "March", "April", "May", "June", "July",
             "August", "September", "October", "November", "December"]

# ----------------------------------------------------------------- tanggal ---

def default_range(today=None):
    """Jumat minggu lalu s/d Kamis minggu ini (Kamis terakhir <= hari ini)."""
    today = today or date.today()
    end = today - timedelta(days=(today.weekday() - 3) % 7)  # Kamis = weekday 3
    return end - timedelta(days=6), end


def report_filename(start, end):
    """Contoh: HSE周报 2026年10月30日11月5日 (Weekly Report HSE, 30 October-5 November 2026).xlsx"""
    if start.year == end.year:
        zh = f"{start.year}年{start.month}月{start.day}日{end.month}月{end.day}日"
        if start.month == end.month:
            en = f"{start.day}-{end.day} {MONTHS_EN[end.month - 1]} {end.year}"
        else:
            en = (f"{start.day} {MONTHS_EN[start.month - 1]}-"
                  f"{end.day} {MONTHS_EN[end.month - 1]} {end.year}")
    else:
        zh = f"{start.year}年{start.month}月{start.day}日{end.year}年{end.month}月{end.day}日"
        en = (f"{start.day} {MONTHS_EN[start.month - 1]} {start.year}-"
              f"{end.day} {MONTHS_EN[end.month - 1]} {end.year}")
    return f"HSE周报 {zh} (Weekly Report HSE, {en}).xlsx"


# ------------------------------------------------------------------- unduh ---

def fetch_csv(sheet_id, gid, name, use_cache):
    CACHE.mkdir(exist_ok=True)
    path = CACHE / f"{name}.csv"
    if use_cache and path.exists():
        print(f"[cache] {path.name}")
        return pd.read_csv(path, dtype=str, keep_default_na=False)
    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
    print(f"[unduh] {name} (bisa beberapa menit)...")
    last = None
    for attempt in range(3):
        try:
            r = requests.get(url, timeout=(30, 600))
            r.raise_for_status()
            path.write_bytes(r.content)
            return pd.read_csv(path, dtype=str, keep_default_na=False)
        except Exception as e:  # noqa: BLE001
            last = e
            print(f"  percobaan {attempt + 1} gagal: {e}")
            time.sleep(3)
    if path.exists():
        print(f"  [peringatan] memakai cache lama untuk {name}")
        return pd.read_csv(path, dtype=str, keep_default_na=False)
    raise RuntimeError(f"Gagal mengunduh {name}: {last}")


def split_urls(cell):
    return re.findall(r"https?://[^\s,]+(?:,(?!\s*https?://)[^\s,]*)*", cell or "")


def first_valid(*cells):
    """Gabungkan semua URL foto dari beberapa sel, sesuai urutan."""
    urls = []
    for c in cells:
        urls += split_urls(c)
    return urls


def drive_id(url):
    m = re.search(r"[?&]id=([\w-]+)", url) or re.search(r"/d/([\w-]+)", url)
    return m.group(1) if m else None


def candidate_urls(url):
    if "drive.google.com" in url:
        fid = drive_id(url)
        if not fid:
            return [url]
        return [f"https://drive.google.com/uc?export=download&id={fid}",
                f"https://drive.usercontent.google.com/download?id={fid}&export=download"]
    return [url]


def cache_key(url):
    if "drive.google.com" in url:
        return "gd_" + (drive_id(url) or re.sub(r"\W", "", url)[-40:])
    m = re.search(r"tally\.so/private/([^?]+)\?id=(\w+)", url)
    if m:
        return "tally_" + re.sub(r"\W", "_", m.group(1)) + "_" + m.group(2)
    return "u_" + re.sub(r"\W", "", url)[-60:]


_THREAD_LOCAL = threading.local()
_PERMANENT_HTTP = {400, 401, 403, 404, 410}


def _http_session():
    """Return a thread-local requests.Session with connection pooling."""
    sess = getattr(_THREAD_LOCAL, "session", None)
    if sess is None:
        sess = requests.Session()
        adapter = HTTPAdapter(pool_connections=16, pool_maxsize=16)
        sess.mount("https://", adapter)
        sess.mount("http://", adapter)
        _THREAD_LOCAL.session = sess
    return sess


def get_photo(urls):
    """Ambil SATU foto: URL pertama yang berhasil. Return bytes JPEG terkompres / None."""
    if not urls:
        return None
    for url in urls:
        out = PHOTO_CACHE / (cache_key(url) + ".jpg")
        if out.exists() and out.stat().st_size > 0:
            return out.read_bytes()
        sess = _http_session()
        for cand in candidate_urls(url):
            for attempt in range(2):
                try:
                    r = sess.get(cand, timeout=(10, 30))
                    if r.status_code in _PERMANENT_HTTP:
                        break
                    if r.status_code != 200:
                        if attempt == 0:
                            time.sleep(0.5)
                        continue
                    ctype = r.headers.get("Content-Type", "").lower()
                    if "text/html" in ctype:
                        break
                    img = Image.open(io.BytesIO(r.content))
                    img = img.convert("RGB")
                    img.thumbnail((700, 700))
                    buf = io.BytesIO()
                    img.save(buf, "JPEG", quality=80)
                    data = buf.getvalue()
                    out.write_bytes(data)
                    return data
                except UnidentifiedImageError:
                    break
                except Exception:  # noqa: BLE001
                    if attempt == 0:
                        time.sleep(0.5)
    return None


def fetch_photos(url_lists, max_workers=24):
    """Unduh daftar slot foto secara paralel dengan deduplikasi dan log progres."""
    PHOTO_CACHE.mkdir(parents=True, exist_ok=True)
    total = len(url_lists)
    if total == 0:
        return []

    unique_keys = {}
    results = [None] * total
    for idx, urls in enumerate(url_lists):
        key = tuple(urls)
        if not key:
            continue
        unique_keys.setdefault(key, []).append(idx)

    total_unique = len(unique_keys)
    done = 0
    step = max(1, min(100, total_unique // 10 or 1))
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        fut_map = {ex.submit(get_photo, list(key)): key for key in unique_keys}
        for fut in as_completed(fut_map):
            key = fut_map[fut]
            data = fut.result()
            for idx in unique_keys[key]:
                results[idx] = data
            done += 1
            if done % step == 0 or done == total_unique:
                print(f"  [foto] {done}/{total_unique}", flush=True)
    return results


# -------------------------------------------------------------- data logika ---

def col(df, pattern):
    """Cari kolom berdasarkan awalan/regex nama (case-insensitive)."""
    rx = re.compile(pattern, re.I)
    for c in df.columns:
        if rx.search(c):
            return c
    raise KeyError(f"Kolom tidak ditemukan: {pattern}")


def clean_type(header):
    h = re.sub(r"^\s*\d+\.\s*", "", header)
    h = re.sub(r"\s*\(.*$", "", h)
    return h.strip().upper()


def prepare_inspection(df, start, end):
    c_date = col(df, r"^TANGGAL INSPEKSI")
    d = df.copy()
    d["_date"] = pd.to_datetime(d[c_date], errors="coerce")
    d = d[(d["_date"] >= pd.Timestamp(start)) & (d["_date"] <= pd.Timestamp(end))]
    d = d.sort_values("_date", kind="stable")

    c_type = col(d, r"^TIPE TEMUAN")
    c_hier = col(d, r"^HIRARKI PENGENDALIAN.*\)$|^HIRARKI PENGENDALIAN \(")
    cols = list(d.columns)
    cat_cols = [c for c in cols[cols.index(c_type) + 1:] if re.match(r"^\s*\d+\.\s", c)]

    c_group = col(d, r"^QMB GROUP")
    c_dept = col(d, r"^NAMA DEPARTEMEN")
    c_img = col(d, r"^DOKUMENTASI HAZARD")
    c_level = col(d, r"^LEVEL HAZARD")
    c_pic = col(d, r"^PIC PERBAIKAN")
    c_so = col(d, r"^SAFETY OFFICER")
    c_dead = col(d, r"^DEADLINE PERBAIKAN")
    c_fix = col(d, r"^DOKUMENTASI PERBAIKAN")
    c_stat = col(d, r"^STATUS PERBAIKAN")
    c_rem = col(d, r"^KETERANGAN TAMBAHAN")

    rows = []
    for _, r in d.iterrows():
        htype, desc = "", ""
        for cc in cat_cols:
            if r[cc].strip():
                htype, desc = clean_type(cc), r[cc].strip().upper()
                break
        rows.append({
            "date": r["_date"].to_pydatetime(),
            "unit": r[c_dept].strip().upper(),
            "kind": r[c_type].strip().upper(),
            "area": "KONTRAKTOR" if "KONTRAKTOR" in r[c_group].upper() else "QMB",
            "before": first_valid(r[c_img]),
            "desc": desc,
            "htype": htype,
            "level": r[c_level].strip(),
            "pic": r[c_pic].strip().upper(),
            "so": r[c_so].strip(),
            "deadline": pd.to_datetime(r[c_dead], errors="coerce"),
            "after": first_valid(r[c_fix]),
            "status": r[c_stat].strip().upper(),
            "remark": r[c_rem].strip(),
        })
    return rows


def prepare_training(df, start, end):
    c_date = col(df, r"^TANGGAL KEGIATAN")
    d = df.copy()
    d["_date"] = pd.to_datetime(d[c_date], errors="coerce")
    d = d[(d["_date"] >= pd.Timestamp(start)) & (d["_date"] <= pd.Timestamp(end))]
    d = d.sort_values("_date", kind="stable")

    c_dept = col(d, r"^车间/部门")
    c_for = col(d, r"^PELATIHAN/ KEGIATAN DITUJUKAN")
    c_tema = col(d, r"^TEMA PELATIHAN")
    c_konten = col(d, r"^KONTEN PELATIHAN")
    c_jam = col(d, r"^JAM KEGIATAN")
    c_tka = col(d, r"^Jumlah Peserta TKA")
    c_tki = col(d, r"^Jumlah Peserta TKI")
    c_dur = col(d, r"^DURASI KEGIATAN")
    c_obj = col(d, r"^NAMA DEPARTEMEN/KONTRAKTOR")
    c_prob = col(d, r"培训存在的问题")
    c_hse = col(d, r"^NAMA PERSONIL HSE")
    c_foto = [c for c in d.columns if c.startswith("Foto Dokumentasi")]
    c_abs = [c for c in d.columns if c.startswith("Foto Absensi")]

    def num(v):
        try:
            return int(float(v))
        except (TypeError, ValueError):
            return 0

    out = {"Induksi": [], "SafetyTalk": [], "Pelatihan": [], "Drill": []}
    for _, r in d.iterrows():
        tema = r[c_tema].strip()
        low = tema.lower()
        for_ = r[c_for].strip()
        if "in-house" in low or "inhouse" in low or "pelatihan internal" in low:
            sheet = "Pelatihan"                      # permintaan: hanya kategori in-house training
        elif "induksi" in low:
            sheet = "Induksi"
        elif "safety talk" in low:
            sheet = "SafetyTalk"
        elif "simulasi tanggap darurat" in low or for_.lower().startswith("simulasi darurat"):
            sheet = "Drill"
        else:
            continue
        side = "Kontraktor" if ("kontraktor" in for_.lower() or "kontraktor" in low) else "QMB"
        out[sheet].append({
            "dept": r[c_dept].strip(),
            "tema": tema,
            "konten": r[c_konten].strip(),
            "date": r["_date"].to_pydatetime(),
            "jam": r[c_jam].strip(),
            "obj": r[c_obj].strip(),
            "tka": num(r[c_tka]),
            "tki": num(r[c_tki]),
            "dur": r[c_dur].strip(),
            "prob": "" if r[c_prob].strip() in ("-", "") else r[c_prob].strip(),
            "photo": first_valid(*[r[c] for c in c_foto]),
            "absen": first_valid(*[r[c] for c in c_abs]),
            "hse": r[c_hse].strip(),
            "for": for_,
            "side": side,
            "prod": "Konstruksi" if "konstruksi" in for_.lower() else "Produksi",
        })
    return out


# ------------------------------------------------------------------ excel ---

NS_SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_ETC = "http://www.wps.cn/officeDocument/2017/etCustomData"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

_CTRL_RX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_xml_text(s):
    return _CTRL_RX.sub("", s)


def _excel_serial(dt):
    d = dt.date() if isinstance(dt, datetime) else dt
    return (d - date(1899, 12, 30)).days


def _make_cell(ref, style_id, val, cell_images, is_photo=False):
    attrs = {"r": ref}
    if style_id:
        attrs["s"] = style_id

    if is_photo:
        if val:
            img_id = "ID_" + uuid.uuid4().hex.upper()
            attrs["t"] = "str"
            c = ET.Element(f"{{{NS_SS}}}c", attrs)
            f = ET.SubElement(c, f"{{{NS_SS}}}f")
            f.text = f'_xlfn.DISPIMG("{img_id}",1)'
            v = ET.SubElement(c, f"{{{NS_SS}}}v")
            v.text = f'=DISPIMG("{img_id}",1)'
            cell_images.append((img_id, val))
            return c
        attrs["t"] = "inlineStr"
        c = ET.Element(f"{{{NS_SS}}}c", attrs)
        is_el = ET.SubElement(c, f"{{{NS_SS}}}is")
        t_el = ET.SubElement(is_el, f"{{{NS_SS}}}t")
        t_el.text = "(foto tidak tersedia)"
        return c

    if val is None or val == "":
        return ET.Element(f"{{{NS_SS}}}c", attrs)

    if isinstance(val, (datetime, date)):
        c = ET.Element(f"{{{NS_SS}}}c", attrs)
        v = ET.SubElement(c, f"{{{NS_SS}}}v")
        v.text = str(_excel_serial(val))
        return c

    if isinstance(val, (int, float)):
        c = ET.Element(f"{{{NS_SS}}}c", attrs)
        v = ET.SubElement(c, f"{{{NS_SS}}}v")
        v.text = str(val)
        return c

    attrs["t"] = "inlineStr"
    c = ET.Element(f"{{{NS_SS}}}c", attrs)
    is_el = ET.SubElement(c, f"{{{NS_SS}}}is")
    t_el = ET.SubElement(is_el, f"{{{NS_SS}}}t")
    txt = _clean_xml_text(str(val))
    if txt.startswith(" ") or txt.endswith(" ") or "\n" in txt:
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_el.text = txt
    return c


def _register_ss_ns():
    ET.register_namespace("", NS_SS)
    ET.register_namespace("r", NS_R)
    ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
    ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
    ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
    ET.register_namespace("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
    ET.register_namespace("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")


def _replace_sheet_rows(xml_bytes, header_max_row, template_row_num, col_letters,
                        rows_data, photo_cols, row_heights, cell_images):
    _register_ss_ns()
    root = ET.fromstring(xml_bytes)
    sheet_data = root.find(f"{{{NS_SS}}}sheetData")

    col_styles = {}
    tmpl_row_attrib = {}
    keep_rows = []
    for row in list(sheet_data):
        rnum = int(row.attrib.get("r", "0"))
        if rnum == template_row_num:
            tmpl_row_attrib = {k: v for k, v in row.attrib.items() if k != "r"}
            for c in row.findall(f"{{{NS_SS}}}c"):
                col = re.match(r"([A-Z]+)", c.attrib.get("r", "")).group(1)
                if "s" in c.attrib:
                    col_styles[col] = c.attrib["s"]
        if rnum <= header_max_row:
            keep_rows.append(row)
        sheet_data.remove(row)

    for row in keep_rows:
        sheet_data.append(row)

    start_row = header_max_row + 1
    for idx, (vals, ht) in enumerate(zip(rows_data, row_heights)):
        rnum = start_row + idx
        r_attrib = dict(tmpl_row_attrib)
        r_attrib["r"] = str(rnum)
        if ht is not None:
            r_attrib["ht"] = str(ht)
            r_attrib["customHeight"] = "1"
        row_el = ET.Element(f"{{{NS_SS}}}row", r_attrib)
        for col, val in zip(col_letters, vals):
            row_el.append(_make_cell(
                f"{col}{rnum}",
                col_styles.get(col),
                val,
                cell_images,
                is_photo=(col in photo_cols),
            ))
        sheet_data.append(row_el)

    last_row = max(header_max_row, start_row + len(rows_data) - 1)
    dim = root.find(f"{{{NS_SS}}}dimension")
    if dim is not None:
        dim.set("ref", f"A1:{col_letters[-1]}{last_row}")

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _update_summary_xml(xml_bytes, summary_vals):
    _register_ss_ns()
    root = ET.fromstring(xml_bytes)
    for c in root.iter(f"{{{NS_SS}}}c"):
        ref = c.attrib.get("r")
        if ref in summary_vals:
            f_el = c.find(f"{{{NS_SS}}}f")
            if f_el is not None:
                c.remove(f_el)
            if "t" in c.attrib:
                del c.attrib["t"]
            v_el = c.find(f"{{{NS_SS}}}v")
            if v_el is None:
                v_el = ET.SubElement(c, f"{{{NS_SS}}}v")
            v_el.text = str(summary_vals[ref])
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _update_chart_xml(xml_bytes, series_values):
    ET.register_namespace("c", NS_CHART)
    ET.register_namespace("a", NS_A)
    ET.register_namespace("r", NS_R)
    root = ET.fromstring(xml_bytes)
    sers = list(root.iter(f"{{{NS_CHART}}}ser"))
    for ser, vals in zip(sers, series_values):
        val_el = ser.find(f"{{{NS_CHART}}}val")
        if val_el is None:
            continue
        cache = val_el.find(f".//{{{NS_CHART}}}numCache")
        if cache is None:
            continue
        for pt in list(cache.findall(f"{{{NS_CHART}}}pt")):
            cache.remove(pt)
        pc = cache.find(f"{{{NS_CHART}}}ptCount")
        if pc is None:
            pc = ET.SubElement(cache, f"{{{NS_CHART}}}ptCount")
        pc.set("val", str(len(vals)))
        for idx, v in enumerate(vals):
            pt = ET.SubElement(cache, f"{{{NS_CHART}}}pt", {"idx": str(idx)})
            v_el = ET.SubElement(pt, f"{{{NS_CHART}}}v")
            v_el.text = str(v)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _build_cellimages_xml(cell_images):
    ET.register_namespace("xdr", NS_XDR)
    ET.register_namespace("r", NS_R)
    ET.register_namespace("a", NS_A)
    ET.register_namespace("etc", NS_ETC)
    ET.register_namespace("", NS_REL)

    ci_root = ET.Element(f"{{{NS_ETC}}}cellImages")
    ci_rels = ET.Element(f"{{{NS_REL}}}Relationships")

    for idx, (img_id, _data) in enumerate(cell_images, 1):
        rid = f"rId{idx}"
        ET.SubElement(ci_rels, f"{{{NS_REL}}}Relationship", {
            "Id": rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
            "Target": f"media/cellimg_{idx}.jpeg",
        })
        ci = ET.SubElement(ci_root, f"{{{NS_ETC}}}cellImage")
        pic = ET.SubElement(ci, f"{{{NS_XDR}}}pic")
        nv = ET.SubElement(pic, f"{{{NS_XDR}}}nvPicPr")
        ET.SubElement(nv, f"{{{NS_XDR}}}cNvPr", {"id": str(idx), "name": img_id})
        cnv = ET.SubElement(nv, f"{{{NS_XDR}}}cNvPicPr")
        ET.SubElement(cnv, f"{{{NS_A}}}picLocks", {"noChangeAspect": "1"})
        bf = ET.SubElement(pic, f"{{{NS_XDR}}}blipFill")
        ET.SubElement(bf, f"{{{NS_A}}}blip", {f"{{{NS_R}}}embed": rid})
        st = ET.SubElement(bf, f"{{{NS_A}}}stretch")
        ET.SubElement(st, f"{{{NS_A}}}fillRect")
        sp = ET.SubElement(pic, f"{{{NS_XDR}}}spPr")
        xf = ET.SubElement(sp, f"{{{NS_A}}}xfrm")
        ET.SubElement(xf, f"{{{NS_A}}}off", {"x": "0", "y": "0"})
        ET.SubElement(xf, f"{{{NS_A}}}ext", {"cx": "2857500", "cy": "1905000"})
        pg = ET.SubElement(sp, f"{{{NS_A}}}prstGeom", {"prst": "rect"})
        ET.SubElement(pg, f"{{{NS_A}}}avLst")
        ET.SubElement(sp, f"{{{NS_A}}}noFill")
        ln = ET.SubElement(sp, f"{{{NS_A}}}ln")
        ET.SubElement(ln, f"{{{NS_A}}}noFill")

    return (
        ET.tostring(ci_root, encoding="utf-8", xml_declaration=True),
        ET.tostring(ci_rels, encoding="utf-8", xml_declaration=True),
    )


def fill_template(template_path, out_path, hazard, s6, train, p_h, p_6, p_t):
    """Salin template asli dan perbarui hanya isi data, Summary, grafik, dan foto DISPIMG."""
    if not template_path.exists():
        raise FileNotFoundError(f"Template tidak ditemukan: {template_path}")

    with zipfile.ZipFile(template_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        wb_rels = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rmap = {el.attrib["Id"]: el.attrib["Target"] for el in wb_rels}
        sheet_paths = {}
        for s in wb_xml.iter(f"{{{NS_SS}}}sheet"):
            rid = s.attrib[f"{{{NS_R}}}id"]
            target = rmap[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            sheet_paths[s.attrib["name"]] = target

        drawing_media = set()
        for name in zin.namelist():
            if name.startswith("xl/drawings/_rels/") and name.endswith(".rels"):
                drels = ET.fromstring(zin.read(name))
                for rel in drels:
                    tgt = rel.attrib.get("Target", "")
                    if "media/" in tgt:
                        drawing_media.add("xl/media/" + tgt.split("media/")[-1])

        old_ci_media = set()
        if "xl/_rels/cellimages.xml.rels" in zin.namelist():
            crels = ET.fromstring(zin.read("xl/_rels/cellimages.xml.rels"))
            for rel in crels:
                tgt = rel.attrib.get("Target", "")
                if "media/" in tgt:
                    mpath = "xl/media/" + tgt.split("media/")[-1]
                    if mpath not in drawing_media:
                        old_ci_media.add(mpath)

        # Hitung nilai Summary
        combos = [(hazard, "QMB"), (hazard, "KONTRAKTOR"), (s6, "QMB"), (s6, "KONTRAKTOR")]
        counts = []
        closed = []
        for rows, key in combos:
            sel = [x for x in rows if x["area"] == key]
            counts.append(len(sel))
            closed.append(sum(1 for x in sel if x["status"] == "CLSD"))
        tot_found = sum(counts)
        tot_closed = sum(closed)
        rates = [(c / tot_found if tot_found else 0.0) for c in closed]

        def stat(rows, pred):
            sel = [x for x in rows if pred(x)]
            return len(sel), sum(x["tka"] + x["tki"] for x in sel)

        tr_stats = [
            stat(train["Induksi"], lambda x: x["side"] == "QMB"),
            stat(train["Induksi"], lambda x: x["side"] == "Kontraktor"),
            stat(train["SafetyTalk"], lambda x: x["prod"] == "Konstruksi"),
            stat(train["SafetyTalk"], lambda x: x["prod"] == "Produksi"),
            stat(train["Pelatihan"], lambda x: x["side"] == "QMB"),
            stat(train["Pelatihan"], lambda x: x["side"] == "Kontraktor"),
            stat(train["Drill"], lambda x: True),
        ]

        summary_vals = {
            "E8": counts[0], "F8": closed[0], "G8": rates[0],
            "E9": counts[1], "F9": closed[1], "G9": rates[1],
            "E10": counts[2], "F10": closed[2], "G10": rates[2],
            "E11": counts[3], "F11": closed[3], "G11": rates[3],
            "E12": tot_found, "F12": tot_closed,
        }
        for idx, (sesi, org) in enumerate(tr_stats):
            summary_vals[f"N{7 + idx}"] = sesi
            summary_vals[f"O{7 + idx}"] = org

        cell_images = []
        insp_cols = list("ABCDEFGHIJKLM")
        train_cols = list("ABCDEFGHIJKLMN")

        def build_insp_rows(rows, photos):
            data_rows, heights = [], []
            for n, (r, (pb, pa)) in enumerate(zip(rows, photos), 1):
                dl = r["deadline"]
                dl_val = dl.to_pydatetime() if hasattr(dl, "to_pydatetime") else (dl if pd.notna(dl) else None)
                data_rows.append([
                    n, r["date"], r["unit"], pb, r["desc"], r["htype"], r["level"],
                    r["pic"], r["so"], dl_val,
                    pa, r["status"], r["remark"] or None,
                ])
                heights.append(144)
            return data_rows, heights

        def build_train_rows(rows, photos):
            data_rows, heights = [], []
            for n, (r, (pf, pa)) in enumerate(zip(rows, photos), 1):
                data_rows.append([
                    r["dept"], n, r["tema"], r["konten"], r["date"], r["jam"],
                    r["obj"], r["tka"], r["tki"], r["dur"], r["prob"] or None,
                    pf, pa, r["hse"],
                ])
                heights.append(min(409, max(222, 15 * (r["konten"].count("\n") + 2))))
            return data_rows, heights

        patches = {
            sheet_paths["Summary"]: _update_summary_xml(zin.read(sheet_paths["Summary"]), summary_vals),
            "xl/charts/chart1.xml": _update_chart_xml(
                zin.read("xl/charts/chart1.xml"),
                [[x[0] for x in tr_stats], [x[1] for x in tr_stats]],
            ),
            "xl/charts/chart2.xml": _update_chart_xml(
                zin.read("xl/charts/chart2.xml"),
                [counts, closed, rates],
            ),
        }

        for sname in ["Induksi", "SafetyTalk", "Pelatihan", "Drill"]:
            sp = sheet_paths[sname]
            d_rows, d_hts = build_train_rows(train[sname], p_t[sname])
            patches[sp] = _replace_sheet_rows(
                zin.read(sp), 3, 4, train_cols, d_rows, {"L", "M"}, d_hts, cell_images,
            )

        for sname, rows, photos in [("Inspeksi-Hazard", hazard, p_h), ("Inspeksi-6S", s6, p_6)]:
            sp = sheet_paths[sname]
            d_rows, d_hts = build_insp_rows(rows, photos)
            patches[sp] = _replace_sheet_rows(
                zin.read(sp), 1, 2, insp_cols, d_rows, {"D", "K"}, d_hts, cell_images,
            )

        ci_xml, ci_rels_xml = _build_cellimages_xml(cell_images)
        patches["xl/cellimages.xml"] = ci_xml
        patches["xl/_rels/cellimages.xml.rels"] = ci_rels_xml

        tmp_path = out_path.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in old_ci_media or item.filename in patches:
                    continue
                zout.writestr(item, zin.read(item.filename))
            for fname, content in patches.items():
                zout.writestr(fname, content)
            for idx, (_img_id, data) in enumerate(cell_images, 1):
                zout.writestr(f"xl/media/cellimg_{idx}.jpeg", data, compress_type=zipfile.ZIP_STORED)

        tmp_path.replace(out_path)


def build(start, end, use_cache, outdir, template=TEMPLATE):
    insp_df = fetch_csv(INSPECTION_ID, INSPECTION_GID, "inspeksi", use_cache)
    train_df = fetch_csv(TRAINING_ID, TRAINING_GID, "pelatihan", use_cache)

    insp = prepare_inspection(insp_df, start, end)
    hazard = [r for r in insp if "BAHAYA" in r["kind"]]
    s6 = [r for r in insp if "6S" in r["kind"]]
    train = prepare_training(train_df, start, end)

    print(f"Periode {start} s/d {end}")
    print(f"  Bahaya Tersembunyi: {len(hazard)} | Pelanggaran 6S: {len(s6)}")
    print("  Pelatihan: " + ", ".join(f"{k}={len(v)}" for k, v in train.items()))

    print("Mengunduh foto (1 foto per entri)...")

    all_slots = []
    for r in hazard:
        all_slots.extend((r["before"], r["after"]))
    for r in s6:
        all_slots.extend((r["before"], r["after"]))
    for k in train:
        for r in train[k]:
            all_slots.extend((r["photo"], r["absen"]))

    flat_photos = fetch_photos(all_slots)
    pos = 0

    def take_pairs(n):
        nonlocal pos
        pairs = [(flat_photos[pos + 2 * i], flat_photos[pos + 2 * i + 1]) for i in range(n)]
        pos += 2 * n
        return pairs

    p_h = take_pairs(len(hazard))
    p_6 = take_pairs(len(s6))
    p_t = {k: take_pairs(len(v)) for k, v in train.items()}
    missing = sum(1 for x in flat_photos if x is None)
    if missing:
        print(f"  [info] {missing} foto tidak tersedia/tidak terunduh (ditandai di laporan)")

    outdir.mkdir(parents=True, exist_ok=True)
    out = outdir / report_filename(start, end)
    fill_template(template, out, hazard, s6, train, p_h, p_6, p_t)
    print(f"Selesai: {out}")
    return out


def parse_date(s):
    return datetime.strptime(s, "%Y-%m-%d").date()


def main():
    ap = argparse.ArgumentParser(description="Agen laporan mingguan HSE")
    ap.add_argument("--start", type=parse_date, help="Tanggal mulai YYYY-MM-DD (default: Jumat minggu lalu)")
    ap.add_argument("--end", type=parse_date, help="Tanggal akhir YYYY-MM-DD (default: Kamis minggu ini)")
    ap.add_argument("--use-cache", action="store_true", help="Pakai data unduhan sebelumnya")
    ap.add_argument("--outdir", type=Path, default=BASE, help="Folder hasil (default: folder script)")
    ap.add_argument("--template", type=Path, default=TEMPLATE, help="File Excel template asli")
    a = ap.parse_args()
    d_start, d_end = default_range()
    start, end = a.start or d_start, a.end or d_end
    if a.start and not a.end:
        end = start + timedelta(days=6)
    if a.end and not a.start:
        start = end - timedelta(days=6)
    if start > end:
        sys.exit("Tanggal mulai harus <= tanggal akhir")
    build(start, end, a.use_cache, a.outdir, a.template)


if __name__ == "__main__":
    main()
