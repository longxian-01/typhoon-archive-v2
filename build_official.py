import zipfile
import xml.etree.ElementTree as ET
import re
import json
import shutil
from pathlib import Path

BASE = Path(__file__).resolve().parent
XLSX = BASE / "官评.xlsx"
OUT = BASE / "data" / "typhoons.js"
BACKUP = BASE / "data" / "typhoons_wind_backup.js"

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

def parse_num(v):
    if v is None:
        return None
    s = str(v).strip()
    if s in ("", "—", "-", "/", "NA", "N/A"):
        return None
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None

def norm_code(v):
    if v is None:
        return ""
    s = str(v).strip()
    if s.endswith(".0"):
        s = s[:-2]
    if re.match(r"^\d{1,4}$", s):
        return s.zfill(4)
    return ""

def calc_beaufort(ms):
    if ms is None:
        return None
    if ms >= 56.1: return 17
    if ms >= 51.0: return 16
    if ms >= 46.2: return 15
    if ms >= 41.5: return 14
    if ms >= 37.0: return 13
    if ms >= 32.7: return 12
    if ms >= 28.5: return 11
    if ms >= 24.5: return 10
    if ms >= 20.8: return 9
    if ms >= 17.2: return 8
    if ms >= 13.9: return 7
    if ms >= 10.8: return 6
    return 5

def infer_category(kts):
    if kts is None:
        return ""
    if kts >= 137: return "C5"
    if kts >= 113: return "C4"
    if kts >= 96: return "C3"
    if kts >= 83: return "C2"
    if kts >= 64: return "C1"
    if kts >= 34: return "TS"
    return "TD"

def read_xlsx_rows(path):
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall(f"{NS}si"):
            texts = [t.text or "" for t in si.iter(f"{NS}t")]
            shared.append("".join(texts))

    sheets = [n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
    sheets.sort(key=lambda x: int(re.search(r"sheet(\d+)", x).group(1)))

    all_rows = []
    for sh in sheets:
        root = ET.fromstring(z.read(sh))
        sheet_rows = []
        for row in root.findall(f".//{NS}sheetData/{NS}row"):
            vals = {}
            for c in row.findall(f"{NS}c"):
                ref = c.attrib.get("r", "")
                m = re.match(r"([A-Z]+)", ref)
                if not m:
                    continue
                letters = m.group(1)
                col = 0
                for ch in letters:
                    col = col * 26 + (ord(ch) - ord("A") + 1)
                col -= 1

                t = c.attrib.get("t")
                v_el = c.find(f"{NS}v")
                val = None
                if t == "s" and v_el is not None:
                    idx = int(v_el.text)
                    val = shared[idx] if idx < len(shared) else ""
                elif t == "inlineStr":
                    is_el = c.find(f"{NS}is")
                    if is_el is not None:
                        val = "".join(x.text or "" for x in is_el.iter(f"{NS}t"))
                elif v_el is not None:
                    val = v_el.text
                vals[col] = val
            if vals:
                mx = max(vals.keys())
                sheet_rows.append([vals.get(i) for i in range(mx + 1)])
        # Only the annual data sheets have the official-review header.  Skip
        # 年度汇总 / 说明 so their rows cannot masquerade as storm records.
        header = sheet_rows[0] if sheet_rows else []
        if len(header) >= 19 and header[0] == "编号" and header[1] == "CMA编号" and header[13] == "CMA ACE":
            all_rows.extend(sheet_rows)
    return all_rows

def parse_old_typhoon_js(txt):
    """Parse the legacy window.TYPHOON_DATA JS object-literal array as JSON."""
    m = re.search(r"window\.TYPHOON_DATA\s*=\s*(\[.*\])\s*;?", txt, re.S)
    if not m:
        raise ValueError("未找到 window.TYPHOON_DATA = [...]")

    # Split on complete double-quoted strings so their contents stay untouched.
    # Only bare object keys and trailing commas in the outside chunks are fixed.
    parts = re.split(r'("(?:\\.|[^"\\])*")', m.group(1))
    cleaned = []
    for i, part in enumerate(parts):
        if i % 2 == 1:
            cleaned.append(part)
            continue
        part = re.sub(r'([{,]\s*)([A-Za-z_][A-Za-z0-9_]*)(\s*:)', r'\1"\2"\3', part)
        part = re.sub(r',\s*([}\]])', r'\1', part)
        cleaned.append(part)

    arr = json.loads("".join(cleaned))
    if not isinstance(arr, list):
        raise ValueError("window.TYPHOON_DATA 不是数组")
    return arr

def main():
    if not XLSX.exists():
        raise SystemExit(f"找不到文件：{XLSX}")

    # 1. 读取旧 typhoons.js（保留2026风评和南大西洋卡塔琳娜）
    existing = {}
    if OUT.exists():
        try:
            shutil.copy2(OUT, BACKUP)
            txt = OUT.read_text(encoding="utf-8")
            old_arr = parse_old_typhoon_js(txt)
            old_existing = {}
            for x in old_arr:
                code = str(x.get("code", "")).zfill(4)
                old_existing[code] = x
            existing = old_existing
        except Exception as e:
            existing = {}
            print(f"警告：读取旧数据 {OUT.name} 失败，已忽略旧记录并继续：{e}")
    # 避免南大西洋卡塔琳娜和西太 0401 苏特冲突
    if "0401" in existing and existing["0401"].get("region") == "南大西洋":
        cat = existing.pop("0401")
        cat["code"] = "SA0401"
        existing["SA0401"] = cat

    # 2. 读官评.xlsx
    rows = read_xlsx_rows(XLSX)
    records = {}
    missing_cma = []
    missing_jtwc = []

    for row in rows:
        if not row:
            continue
        code = norm_code(row[0] if len(row) > 0 else None)
        if not code:
            continue

        cn = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ""
        en = str(row[3]).strip() if len(row) > 3 and row[3] is not None else ""
        if not cn and not en:
            continue

        cma_ms = parse_num(row[4] if len(row) > 4 else None)
        cma_p = parse_num(row[5] if len(row) > 5 else None)
        cma_lv = str(row[6]).strip() if len(row) > 6 and row[6] else ""

        jma_kts = parse_num(row[7] if len(row) > 7 else None)
        jma_p = parse_num(row[8] if len(row) > 8 else None)
        jma_lv = str(row[9]).strip() if len(row) > 9 and row[9] else ""

        jtwc_kts = parse_num(row[10] if len(row) > 10 else None)
        jtwc_p = parse_num(row[11] if len(row) > 11 else None)
        jtwc_lv = str(row[12]).strip() if len(row) > 12 and row[12] else ""

        cma_ace = parse_num(row[13] if len(row) > 13 else None)
        cma_dur = parse_num(row[14] if len(row) > 14 else None)

        jma_ace = parse_num(row[15] if len(row) > 15 else None)
        jma_dur = parse_num(row[16] if len(row) > 16 else None)

        jtwc_ace = parse_num(row[17] if len(row) > 17 else None)
        jtwc_dur = parse_num(row[18] if len(row) > 18 else None)

        if cma_ms is None:
            missing_cma.append(code)
        if jtwc_kts is None:
            missing_jtwc.append(code)

        yy = int(code[:2])
        year = 2000 + yy if yy <= 30 else 1900 + yy

        official_kts = jtwc_kts if jtwc_kts is not None else (jma_kts if jma_kts is not None else (round(cma_ms * 1.94384) if cma_ms is not None else None))
        official_p = cma_p if cma_p is not None else (jma_p if jma_p is not None else jtwc_p)
        official_ace = cma_ace if cma_ace is not None else (jma_ace if jma_ace is not None else jtwc_ace)
        official_dur = cma_dur if cma_dur is not None else (jma_dur if jma_dur is not None else jtwc_dur)
        official_nature = cma_lv or jma_lv or jtwc_lv
        category = jtwc_lv or infer_category(official_kts)

        item = existing.get(code)
        if not item:
            item = {
                "code": code,
                "cn": cn,
                "en": en,
                "year": year,
                "month": None,
                "region": "西北太平洋",
                "beaufort": calc_beaufort(cma_ms),
                "kts": official_kts,
                "kmh": round(official_kts * 1.852) if official_kts else None,
                "cma": cma_ms,
                "pressure": official_p,
                "category": category,
                "ace": official_ace,
                "nature": official_nature,
                "duration": official_dur if official_dur is not None else "",
                "note": "",
                "satImg": "",
                "trackImg": ""
            }
        else:
            item.setdefault("year", year)
            item.setdefault("region", "西北太平洋")
            item["cn"] = cn or item.get("cn", "")
            item["en"] = en or item.get("en", "")

        item.update({
            "officialKts": official_kts,
            "officialPressure": official_p,
            "officialAce": official_ace,
            "officialDuration": official_dur if official_dur is not None else "",
            "officialNature": official_nature,
            "officialSize": item.get("officialSize", None),
            "cmaKts": cma_ms,
            "cmaPressure": cma_p,
            "cmaLevel": cma_lv,
            "cmaAce": cma_ace,
            "cmaDuration": cma_dur,
            "jmaKts": jma_kts,
            "jmaPressure": jma_p,
            "jmaLevel": jma_lv,
            "jmaAce": jma_ace,
            "jmaDuration": jma_dur,
            "jtwcKts": jtwc_kts,
            "jtwcPressure": jtwc_p,
            "jtwcLevel": jtwc_lv,
            "jtwcAce": jtwc_ace,
            "jtwcDuration": jtwc_dur
        })
        records[code] = item

    # 合并旧记录（比如南大西洋卡塔琳娜）
    all_data = dict(existing)
    all_data.update(records)
    final_list = sorted(all_data.values(), key=lambda x: (int(x.get("year") or 0), str(x.get("code", ""))))

    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("window.TYPHOON_DATA = " + json.dumps(final_list, ensure_ascii=False, indent=2) + ";\n", encoding="utf-8")

    print(f"OK! 共写入 {len(final_list)} 条到 {OUT}")
    years = sorted(set(int(x.get("year")) for x in final_list if x.get("year")))
    print("年份范围:", years[0] if years else "-", "~", years[-1] if years else "-")
    print("2026条数:", sum(1 for x in final_list if x.get("year") == 2026))
    print("CMA风速缺失数:", len(missing_cma))
    print("JTWC风速缺失数:", len(missing_jtwc))

if __name__ == "__main__":
    main()
