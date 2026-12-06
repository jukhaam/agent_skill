# -*- coding: utf-8 -*-
"""
表格批量中英互译工具（CSV / XLSX / XLSM；有道网页版 + 逐条并发 + 缓存 + 校验）。

核心原则（忘了任意一条都可能翻车）：
  1. 绝不用 || 把多句拼在一起翻译 —— 会把相邻句子合并/截断，导致译文整体错位，
     且错位后每句都是通顺译文，肉眼极难发现。必须逐条翻译。
  2. 先按唯一文本去重，再翻译，结果写 JSON 缓存，可中断续跑、只翻新文本；
     缓存按方向分文件，en2zh / zh2en 不混用。
  3. 8 路并发 + 失败重试；短句/术语偶发返回空，用人工词典兜底。
  4. 变量名(Name)列不要直译 —— 用"前缀词典 + 驼峰词根词典"规则化翻译，
     中译英时反向复用同一份词典；医学缩写保留国际通用写法。
  5. 生成复制件到新目录，绝不改动原文件。
  6. Excel 读写只用标准库 zipfile + ElementTree，不依赖 openpyxl/pandas。

用法：
  python translate_table.py --input <csv/xlsx路径> [--input <表2>] \
      --outdir <输出目录> [--direction en2zh|zh2en] \
      [--name-col Name] [--label-col Label] \
      [--dict <词典json>] [--cache <缓存json>] [--workers 8] [--qc 15]

输出：
  <outdir>/<原名>_中英对照.<ext>   在原列后紧邻插入译文列（_中文 或 _英文），其余列后移
  <cache>                          译文缓存 JSON（键=原文，值=译文）
"""
import argparse
import csv
import html as html_mod
import json
import os
import random
import re
import time
import urllib.parse
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape
from concurrent.futures import ThreadPoolExecutor, as_completed

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
# 词根词典里以小写保存、但中译英时必须全大写的常见医学缩写
ACRONYMS = {"gcs", "iss", "ais", "gose", "gupi", "mri", "ct", "icu", "nih",
            "wbc", "tb", "emr", "icd", "nifti", "pet", "eeg", "ecg"}
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


# ---------------- 表格读写：CSV ----------------
def read_csv(path):
    """按 utf-8-sig -> gb18030 -> utf-8 自动回退，兼容中文 Excel 导出的 CSV。"""
    last_error = None
    for enc in ("utf-8-sig", "gb18030", "utf-8", "cp1252"):
        try:
            with open(path, encoding=enc, newline="") as f:
                reader = csv.DictReader(f)
                fieldnames = reader.fieldnames or []
                raw = [dict(r) for r in reader]
            break
        except UnicodeDecodeError as e:
            last_error = e
    else:
        raise ValueError("无法解码 CSV（已尝试 utf-8-sig/gb18030/utf-8/cp1252）: %s" % path) from last_error

    cols = [c for c in fieldnames if c]
    # 多出来的列（无表头或表头重复）不要静默丢掉
    extra_keys = []
    for r in raw:
        for k in r:
            if k is None or k not in cols:
                extra_keys.append(k)
    for k in dict.fromkeys(extra_keys):
        name = "Column_%d" % (len(cols) + 1) if k is None else str(k)
        while name in cols:
            name += "_2"
        cols.append(name)
        for r in raw:
            if k is None:
                r[name] = "|".join(str(x) for x in (r.get(k) or []))
            else:
                r[name] = r.get(k, "")
    rows = [{c: (r.get(c) if r.get(c) is not None else "") for c in cols} for r in raw]
    return cols, rows


def write_csv(path, cols, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})


# ---------------- 表格读写：XLSX（标准库实现） ----------------
def _q(tag):
    return "{%s}%s" % (NS_MAIN, tag)


def _col_index(ref):
    m = re.match(r"[A-Za-z]+", ref or "")
    if not m:
        return None
    n = 0
    for ch in m.group(0).upper():
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _col_letter(n):
    s = ""
    n += 1
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def list_sheet_names(path):
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        return [s.get("name") for s in wb.iter(_q("sheet"))]


def _resolve_sheet(z, names, sheet):
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = list(wb.iter(_q("sheet")))
    if not sheets:
        raise ValueError("工作簿没有工作表")
    if sheet is None:
        chosen = sheets[0]
    elif isinstance(sheet, int):
        if sheet < 1 or sheet > len(sheets):
            raise ValueError("工作表序号 %d 越界（1-%d）" % (sheet, len(sheets)))
        chosen = sheets[sheet - 1]
    else:
        matches = [s for s in sheets if s.get("name") == str(sheet)]
        if not matches:
            raise ValueError("找不到工作表 %r；可用: %s" % (sheet, ", ".join(list_sheet_names_from_wb(wb))))
        chosen = matches[0]

    rid = chosen.get("{%s}id" % NS_REL)
    target = None
    if "xl/_rels/workbook.xml.rels" in names:
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        for rel in rels:
            if rel.get("Id") == rid:
                target = rel.get("Target")
                break
    if not target:
        cand = sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
        target = cand[0] if cand else None
    if not target:
        raise ValueError("找不到工作表 XML")
    target = target.lstrip("/")
    if not target.startswith("xl/"):
        target = "xl/" + target
    if target not in names:
        cand = sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
        target = cand[0] if cand else target
    return chosen.get("name"), target


def list_sheet_names_from_wb(wb):
    return [s.get("name") for s in wb.iter(_q("sheet"))]


def read_xlsx(path, sheet=None):
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall(_q("si")):
                shared.append("".join(t.text or "" for t in si.iter(_q("t"))))

        sheet_name, target = _resolve_sheet(z, names, sheet)
        xml = z.read(target)

        n_formula = len(list(ET.fromstring(xml).iter(_q("f"))))
        n_merge = len(list(ET.fromstring(xml).iter(_q("mergeCell"))))
        if n_formula or n_merge:
            print("警告: 工作表 %s 含 %d 个公式、%d 处合并单元格；输出按值写出，不保留公式/格式"
                  % (sheet_name, n_formula, n_merge), flush=True)

        root = ET.fromstring(xml)
        raw_rows = []
        for row in root.iter(_q("row")):
            cells = {}
            for c in row.findall(_q("c")):
                idx = _col_index(c.get("r"))
                if idx is None:
                    continue
                t = c.get("t")
                if t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter(_q("t")))
                else:
                    v = c.find(_q("v"))
                    val = (v.text or "") if v is not None else ""
                    if t == "s" and val:
                        try:
                            val = shared[int(val)]
                        except (ValueError, IndexError):
                            pass
                    elif t == "b":
                        val = "TRUE" if val == "1" else "FALSE"
                cells[idx] = val
            if cells:
                width = max(cells) + 1
                raw_rows.append([cells.get(i, "") for i in range(width)])
            else:
                raw_rows.append([])

    while raw_rows and not any(str(x).strip() for x in raw_rows[-1]):
        raw_rows.pop()
    if not raw_rows:
        return [], []
    width = max(len(r) for r in raw_rows)
    header = raw_rows[0]
    cols, seen = [], {}
    for i in range(width):
        name = str(header[i]).strip() if i < len(header) and header[i] else "Column_%d" % (i + 1)
        if name in seen:
            seen[name] += 1
            name = "%s_%d" % (name, seen[name])
        else:
            seen[name] = 0
        cols.append(name)
    rows = []
    for r in raw_rows[1:]:
        rows.append({cols[i]: (str(r[i]) if i < len(r) and r[i] is not None else "") for i in range(width)})
    return cols, rows


def write_xlsx(path, cols, rows):
    sheet_rows = []
    head = "".join(
        '<c r="%s1" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
        % (_col_letter(i), xml_escape(str(c))) for i, c in enumerate(cols))
    sheet_rows.append('<row r="1">%s</row>' % head)
    for ri, row in enumerate(rows, start=2):
        cells = []
        for ci, c in enumerate(cols):
            v = row.get(c, "")
            if v is None:
                v = ""
            cells.append(
                '<c r="%s%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
                % (_col_letter(ci), ri, xml_escape(str(v))))
        sheet_rows.append('<row r="%d">%s</row>' % (ri, "".join(cells)))
    sheet_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<worksheet xmlns="%s"><sheetData>%s</sheetData></worksheet>'
                 % (NS_MAIN, "".join(sheet_rows)))
    workbook_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<workbook xmlns="%s" xmlns:r="%s"><sheets>'
                    '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'
                    '</sheets></workbook>' % (NS_MAIN, NS_REL))
    content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                     '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                     '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                     '<Default Extension="xml" ContentType="application/xml"/>'
                     '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                     '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                     '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="%s">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                 '</Relationships>' % NS_PKG_REL)
    wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<Relationships xmlns="%s">'
               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
               '</Relationships>' % NS_PKG_REL)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook_xml)
        z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        z.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def read_table(path, sheet=None):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        if sheet not in (None, "", 1, "1"):
            print("警告: CSV 没有工作表概念，已忽略 --sheet=%s" % sheet, flush=True)
        return read_csv(path)
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path, sheet)
    if ext == ".xls":
        raise ValueError("不支持 .xls 旧格式，请先在 Excel 中另存为 .xlsx: %s" % path)
    raise ValueError("不支持的表格格式: %s" % ext)


def write_table(path, cols, rows, out_ext):
    if out_ext == ".csv":
        write_csv(path, cols, rows)
    else:
        write_xlsx(path, cols, rows)


# ---------------- 翻译通道 ----------------
def fetch_one(text, direction="en2zh", endpoint="youdao", timeout=30):
    """逐条翻译，返回译文字符串；失败返回 ''。严禁在此拼接多句。"""
    if not text:
        return ""
    if endpoint != "youdao":
        raise ValueError("unsupported endpoint: %s" % endpoint)
    url = "https://www.youdao.com/result?" + urllib.parse.urlencode({"word": text, "lang": "en"})
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    page = urllib.request.urlopen(req, timeout=timeout).read().decode("utf-8", "ignore")
    if direction == "en2zh":
        m = re.search(r'tran:"([^"]{1,3000})"', page)
        if not m:
            return ""
        v = m.group(1).strip()
        # 有道对短词返回"年龄；时代；寿命"等多义项，只取第一段主译义
        if "；" in v or "; " in v:
            v = re.split(r"[；;]", v)[0].strip()
        return v
    if direction == "zh2en":
        # 中文词条的主译义在 <div class="trans-ce"><a ...>word</a>
        m = re.search(r'class="trans-ce"[^>]*>\s*<a[^>]*>([^<]{1,300})</a>', page)
        if not m:
            # 兜底只认"当前原文"自己的词条，绝不抓页面上其他词条的值
            key = re.escape(text)
            patterns = [
                r'key:"' + key + r'",trans:\[\{value:"([^"]{1,300})"',
                r'\\"key\\":\\"' + key + r'\\",\\"trans\\":\[\{\\"value\\":\\"([^"\\]{1,300})\\"',
            ]
            for pat in patterns:
                m = re.search(pat, page)
                if m:
                    break
        if not m:
            return ""
        v = html_mod.unescape(m.group(1)).strip()
        if "；" in v:
            v = v.split("；")[0].strip()
        return v
    raise ValueError("unsupported direction: %s" % direction)


def has_cjk(s):
    return bool(re.search(r"[\u4e00-\u9fff]", s or ""))


def valid_translation(value, direction, allowed_values=()):
    """目标语言校验：英译中应含中文，中译英不应残留中文。

    人工词典里的纯英文/缩写（如 GCS）视为合法，不误伤。
    """
    v = (value or "").strip()
    if not v:
        return False
    if v in allowed_values:
        return True
    if direction == "en2zh":
        return has_cjk(v)
    return not has_cjk(v)


def translate_unique(texts, cache, cache_path, workers=8, retries=4, endpoint="youdao",
                     direction="en2zh", allowed_values=()):
    """翻译唯一文本集合，结果写入 cache 并落盘；返回 cache。"""
    todo = [t for t in texts if t and t not in cache]
    print("待翻译 %d 条（总 %d 条唯一文本，方向 %s）" % (len(todo), len(texts), direction), flush=True)
    if not todo:
        return cache
    done, suspicious = 0, 0
    allowed = set(allowed_values)
    chunk_size = 120
    for start in range(0, len(todo), chunk_size):
        chunk = todo[start:start + chunk_size]
        with ThreadPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(fetch_one, t, direction, endpoint): t for t in chunk}
            for fu in as_completed(futs):
                t = futs[fu]
                try:
                    v = fu.result()
                except Exception:
                    v = ""
                if not v or v == "?":
                    for a in range(retries):
                        time.sleep(0.4 * (a + 1))
                        try:
                            v = fetch_one(t, direction, endpoint)
                            if v and v != "?":
                                break
                        except Exception:
                            pass
                if v and not valid_translation(v, direction, allowed):
                    suspicious += 1
                    v = ""  # 宁可留空进空值统计，也不把跑偏的译文写进缓存
                cache[t] = v
                done += 1
        json.dump(cache, open(cache_path, "w", encoding="utf-8"), ensure_ascii=False)
        print("  完成 %d/%d" % (done, len(todo)), flush=True)
    if suspicious:
        print("  语言校验可疑 %d 条（已置空，请用 MANUAL 词典补齐）" % suspicious, flush=True)
    return cache


# ---------------- Name 词典翻译（双向复用） ----------------
def load_dict(path):
    if not path or not os.path.exists(path):
        return {}, {}, {}
    d = json.load(open(path, encoding="utf-8"))
    return d.get("PREFIX", {}), d.get("ROOT", {}), d.get("MANUAL", {})


def build_reverse(prefix, roots, manual, for_name=False):
    """中译英时把同一份词典反向复用：中文值 -> 英文键。

    for_name=True 时词根首字母大写（短缩写全大写），拼出合法的驼峰变量名。
    """
    rev = {}
    def eng(k):
        # 缩写/易错词请放进 MANUAL；ROOT 里的常见缩写按 ACRONYMS 全大写
        if not for_name or k in manual:
            return k
        if k.lower() in ACRONYMS:
            return k.upper()
        return k[:1].upper() + k[1:]
    for table in (manual, prefix, roots):
        for k, v in table.items():
            if v and v not in rev:
                rev[v] = eng(k)
    return rev


def apply_manual(cache, manual_for_cache):
    """人工词典是最高优先级：无条件覆盖缓存里的旧机翻（包括非空错译）。

    返回实际发生变更的条数，便于统计和自检。
    """
    changed = 0
    for k, v in manual_for_cache.items():
        if cache.get(k) != v:
            cache[k] = v
            changed += 1
    return changed


def translate_name(name, prefix, roots, manual, direction="en2zh"):
    """前缀词典 + 驼峰词根词典；未命中词根保留原文（多为缩写）。"""
    if not name:
        return ""
    if direction == "zh2en":
        rev = build_reverse(prefix, roots, manual, for_name=True)
        if name in rev:
            return rev[name]
        values = sorted((v for v in rev if len(v) >= 2), key=len, reverse=True)
        out, i = [], 0
        while i < len(name):
            hit = next((v for v in values if name.startswith(v, i)), None)
            if hit:
                out.append(rev[hit])
                i += len(hit)
            else:
                out.append(name[i])
                i += 1
        return "".join(out)

    if name in manual:
        return manual[name]
    if "." in name:
        pre, rest = name.split(".", 1)
        parts = re.findall(r"[A-Z]?[a-z]+|[A-Z]+(?=[A-Z]|$)|[0-9]+", rest)
    else:
        pre, rest = "", name
        parts = re.findall(r"[A-Z]?[a-z]+|[A-Z]+(?=[A-Z]|$)|[0-9]+", rest)
    body = "".join(roots.get(p.lower(), p) for p in parts)
    return (prefix.get(pre, pre) + "." + body) if pre else body


# ---------------- 主流程 ----------------
def process_table(src, outdir, direction, name_col, label_col,
                  prefix, roots, manual, cache, cache_path, workers, endpoint, qc,
                  sheet=None, out_base=None):
    os.makedirs(outdir, exist_ok=True)
    cols, rows = read_table(src, sheet)
    if not rows:
        print("空文件:", src)
        return
    suffix = "_中文" if direction == "en2zh" else "_英文"
    name_t, label_t = name_col + suffix, label_col + suffix

    if label_col in cols:
        labels = list(dict.fromkeys(str(r.get(label_col, "")) for r in rows))
        allowed = set(manual.values()) if direction == "en2zh" else set(manual.keys())
        translate_unique(labels, cache, cache_path, workers=workers,
                         endpoint=endpoint, direction=direction, allowed_values=allowed)
    name_map, unmatched = {}, []
    if name_col in cols:
        for r in rows:
            n = str(r.get(name_col, ""))
            t = translate_name(n, prefix, roots, manual, direction)
            name_map[n] = t
            # 原样保留，或中译英后仍带中文，都说明词典没覆盖好
            if t == n or (direction == "zh2en" and re.search(r"[\u4e00-\u9fff]", t)):
                unmatched.append(n)
        unmatched = list(dict.fromkeys(unmatched))

    newcols = []
    for c in cols:
        newcols.append(c)
        if c == name_col:
            newcols.append(name_t)
        elif c == label_col:
            newcols.append(label_t)

    base = out_base or os.path.splitext(os.path.basename(src))[0]
    src_ext = os.path.splitext(src)[1].lower()
    out_ext = ".csv" if src_ext == ".csv" else ".xlsx"
    outpath = os.path.join(outdir, base + "_中英对照" + out_ext)
    out_rows = []
    for r in rows:
        nr = dict(r)
        if name_col in cols:
            n = str(r.get(name_col, ""))
            nr[name_t] = name_map.get(n, "")
        if label_col in cols:
            nr[label_t] = cache.get(str(r.get(label_col, "")), "")
        out_rows.append(nr)
    write_table(outpath, newcols, out_rows, out_ext)
    print("已生成:", outpath, "|", len(rows), "行", flush=True)

    if unmatched:
        miss_path = os.path.join(outdir, "未命中词典_%s.txt" % direction)
        with open(miss_path, "w", encoding="utf-8") as f:
            f.write("\n".join(unmatched) + "\n")
        print("变量名词典未命中 %d 条，已写入 %s" % (len(unmatched), miss_path), flush=True)

    blank_label = sum(1 for r in rows if label_col in cols and not cache.get(str(r.get(label_col, ""))))
    print("校验: %s 空值 %d 条" % (label_col, blank_label), flush=True)
    if qc and label_col in cols:
        random.seed(42)
        sample = random.sample(rows, min(qc, len(rows)))
        src_lang, tgt_lang = ("EN", "CN") if direction == "en2zh" else ("CN", "EN")
        print("---- 随机抽检 %d 条 ----" % len(sample), flush=True)
        for r in sample:
            print("  %s\n    %s: %s\n    %s: %s" % (
                str(r.get(name_col, ""))[:50], src_lang, str(r.get(label_col, ""))[:60],
                tgt_lang, cache.get(str(r.get(label_col, "")), "")[:60]))
    return outpath


def main():
    ap = argparse.ArgumentParser(description="表格批量中英互译（CSV/XLSX + 逐条并发 + 缓存 + 校验）")
    ap.add_argument("--input", action="append", required=True,
                    help="输入表格路径（.csv/.xlsx/.xlsm），可重复指定多个")
    ap.add_argument("--outdir", required=True, help="输出目录（新建，不动原文件）")
    ap.add_argument("--direction", default="en2zh", choices=["en2zh", "zh2en"],
                    help="翻译方向：en2zh=英译中（默认），zh2en=中译英")
    ap.add_argument("--sheet", default=None,
                    help="Excel 工作表：名称或 1-based 序号；all=逐个工作表输出（默认只读第一个）")
    ap.add_argument("--name-col", default="Name", help="变量名列名，默认 Name")
    ap.add_argument("--label-col", default="Label", help="标签列名，默认 Label")
    ap.add_argument("--dict", default="", help="词典 JSON，含 PREFIX/ROOT/MANUAL（双向复用）")
    ap.add_argument("--cache", default="", help="译文缓存 JSON 路径，默认 translation_cache_<方向>.json")
    ap.add_argument("--workers", type=int, default=8, help="并发数，默认 8")
    ap.add_argument("--endpoint", default="youdao", help="翻译通道，目前 youdao")
    ap.add_argument("--qc", type=int, default=15, help="随机抽检条数，0 表示不抽检")
    args = ap.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    cache_path = args.cache or os.path.join(args.outdir, "translation_cache_%s.json" % args.direction)
    cache = json.load(open(cache_path, encoding="utf-8")) if os.path.exists(cache_path) else {}
    prefix, roots, manual = load_dict(args.dict)

    # 人工词典优先：预注入缓存，这些文本不再走机翻（兜底缩写、短术语、易错词）
    if args.direction == "zh2en":
        manual_for_cache = build_reverse(prefix, roots, manual)
    else:
        manual_for_cache = manual
    injected = apply_manual(cache, manual_for_cache)
    if injected:
        json.dump(cache, open(cache_path, "w", encoding="utf-8"), ensure_ascii=False)
        print("人工词典覆盖/预注入 %d 条（MANUAL 永远优先于旧缓存）" % injected, flush=True)

    def safe(s):
        return re.sub(r'[\\/:*?"<>|]+', "_", str(s))

    # 展开 --sheet all，并为同名输入生成不冲突的输出基名
    tasks = []
    for src in args.input:
        ext = os.path.splitext(src)[1].lower()
        if args.sheet == "all" and ext in (".xlsx", ".xlsm"):
            for name in list_sheet_names(src):
                tasks.append((src, name, safe(name)))
        else:
            sheet = args.sheet
            if isinstance(sheet, str) and sheet.isdigit():
                sheet = int(sheet)
            tasks.append((src, sheet, safe(sheet) if sheet not in (None, 1, "1") else ""))

    used = set()
    for src, sheet, label in tasks:
        base = os.path.splitext(os.path.basename(src))[0] + (("_" + label) if label else "")
        candidate, n = base, 1
        while candidate in used:
            parent = safe(os.path.basename(os.path.dirname(os.path.abspath(src))))
            candidate = "%s_%s_%d" % (parent, base, n) if n > 1 else "%s_%s" % (parent, base)
            n += 1
        used.add(candidate)

        process_table(src, args.outdir, args.direction, args.name_col, args.label_col,
                      prefix, roots, manual, cache, cache_path,
                      args.workers, args.endpoint, args.qc,
                      sheet=sheet, out_base=candidate)


if __name__ == "__main__":
    main()
