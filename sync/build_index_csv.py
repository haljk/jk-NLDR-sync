# -*- coding: utf-8 -*-
"""生成《法规库全量索引.csv》——一张表看全库，代替原来写在文件头里的元数据。

为什么要有这张表：
重建后的法规文件是官方 Word 原件，文件内部不再自带「（法律　公布日期…　效力状态：现行有效）」
这种自造文件头。下游要用公布日期、施行日期、制定机关、效力状态这些元数据，统一从这张表取。

口径：
  * 一行 = 库里一个法规文件（以磁盘实际文件为准，不是以清单为准）
  * 元数据（类别／性质／制定机关／公布日期／施行日期／效力状态／官方标识）来自官方目录快照
  * 正文字数、条款数、指纹、大小按磁盘文件实时计算
  * 对不上官方目录的文件不隐藏，列出来并标记「待核」

用法：
  python sync/build_index_csv.py
输出：data/法规库全量索引.csv（UTF-8 带 BOM，Excel 双击不乱码）
"""
import argparse
import csv
import hashlib
import json
import os
import re
import sys
import time
import unicodedata

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import flk_api as A                                     # noqa: E402
from docx import Document                               # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
CATALOG = os.path.join(DATA, "official_catalog.json")
OUT_CSV = os.path.join(DATA, "法规库全量索引.csv")
LIBRARY = A.library_root()

CAT_ORDER = ["01 宪法", "02 法律", "03 行政法规", "04 监察法规", "05 地方法规", "06 司法解释"]
CAT_LABEL = {"01 宪法": "宪法", "02 法律": "法律", "03 行政法规": "行政法规",
             "04 监察法规": "监察法规", "05 地方法规": "地方法规", "06 司法解释": "司法解释"}

HEADERS = ["序号", "类别", "法规标题", "法规性质", "制定机关", "公布日期", "施行日期",
           "效力状态", "条款数", "正文字数", "文件名", "相对路径", "文件大小KB",
           "内容指纹", "官方标识", "文件更新时间"]

ARTICLE_RE = re.compile(r"第([一二三四五六七八九十百千零〇两]+)条(之[一二三四五六七八九十]+)?")
ARTICLE_LEAD = re.compile(r"^第[一二三四五六七八九十百千零〇两]+条")
OUTLINE_RE = re.compile(r"^(第[一二三四五六七八九十百千零〇\d]+[编章节]|附\s*则)")
WS_RE = re.compile(r"[\s\u3000\u00a0\u200b\ufeff]+")
PUNCT = str.maketrans({"、": "", "《": "", "》": "", "，": "", ",": "", "。": "",
                       "（": "(", "）": ")"})


def _cn2int(s):
    cn = "零一二三四五六七八九"
    units = {"十": 10, "百": 100, "千": 1000}
    total = cur = 0
    for ch in s:
        if ch in cn:
            cur = cn.index(ch)
        elif ch in units:
            total += (cur or 1) * units[ch]
            cur = 0
    return total + cur


def norm_title(s):
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    return WS_RE.sub("", s).translate(PUNCT)


def sha1_of(path):
    h = hashlib.sha1()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def read_docx_stats(path):
    """返回 (正文字数, 条款数)。官方原件开头有标题、题注、目录，目录不计入条款。"""
    doc = Document(path)
    paras = []
    for p in doc.paragraphs:
        for piece in p.text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            t = piece.strip()
            if t:
                paras.append(t)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for piece in cell.text.split("\n"):
                    t = piece.strip()
                    if t:
                        paras.append(t)

    # 目录块：以「目 录」开头，后面紧跟编章标题行
    start = 0
    for i, t in enumerate(paras):
        if re.match(r"^目\s*录$", WS_RE.sub("", t)):
            j = i + 1
            while j < len(paras) and OUTLINE_RE.match(paras[j]):
                j += 1
            start = j
            break
    body = paras[start:] if start else paras
    text = "".join(body)
    # 条款数 = 正文里出现过的、**去重后**的条号个数。
    # 条号连续编号，「第X条之一」按独立一条计；不数「依照第三条」这类引用。
    keys = set()
    for t in body:
        for m in ARTICLE_RE.finditer(t):
            keys.add((_cn2int(m.group(1)), m.group(2) or ""))
    return len(WS_RE.sub("", text)), len(keys)


def load_catalog():
    if not os.path.exists(CATALOG):
        raise SystemExit("缺少 %s，请先跑 sync/fetch_official.py" % CATALOG)
    with open(CATALOG, "r", encoding="utf-8") as fh:
        cat = json.load(fh)
    by_title, by_key = {}, {}
    for it in cat.get("items", []):
        key = (it.get("category"), norm_title(it.get("title")))
        by_key[key] = it
        by_title.setdefault(norm_title(it.get("title")), []).append(it)
    return cat, by_key, by_title


def main():
    ap = argparse.ArgumentParser(description="生成本机法规库全量索引 CSV")
    ap.add_argument("--quiet", action="store_true")
    a = ap.parse_args()

    cat, by_key, by_title = load_catalog()
    official_total = len(cat.get("items", []))

    rows, unmatched = [], []
    t0 = time.time()
    for cat_dir in CAT_ORDER:
        base = os.path.join(LIBRARY, cat_dir)
        if not os.path.isdir(base):
            continue
        for name in sorted(os.listdir(base)):
            if not name.lower().endswith(".docx") or name.startswith("~$"):
                continue
            path = os.path.join(base, name)
            title_file = os.path.splitext(name)[0]
            it = by_key.get((cat_dir, norm_title(title_file)))
            if it is None:
                cands = by_title.get(norm_title(title_file)) or []
                it = cands[0] if cands else None
            note = ""
            if it is None:
                unmatched.append(os.path.relpath(path, ROOT))
            try:
                chars, arts = read_docx_stats(path)
            except Exception as e:
                chars, arts, note = 0, 0, "文件打不开：%s" % str(e)[:60]
            st = os.stat(path)
            rows.append({
                "类别": CAT_LABEL.get(cat_dir, cat_dir),
                "法规标题": it.get("title") if it else title_file,
                "法规性质": (it or {}).get("flxz") or "",
                "制定机关": (it or {}).get("zdjgName") or "",
                "公布日期": (it or {}).get("gbrq") or "",
                "施行日期": (it or {}).get("sxrq") or "",
                "效力状态": (it or {}).get("sxx_label") or ("待核" if it is None else ""),
                "条款数": arts,
                "正文字数": chars,
                "文件名": name,
                "相对路径": os.path.relpath(path, ROOT).replace("\\", "/"),
                "文件大小KB": round(st.st_size / 1024.0, 1),
                "内容指纹": sha1_of(path)[:16],
                "官方标识": (it or {}).get("bbbs") or "",
                "文件更新时间": time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime)),
                "_note": note,
            })
        if not a.quiet:
            print("  %s 完成" % cat_dir, flush=True)

    rows.sort(key=lambda r: (CAT_ORDER.index(next(c for c in CAT_ORDER
                                                if CAT_LABEL.get(c) == r["类别"]))
                             if any(CAT_LABEL.get(c) == r["类别"] for c in CAT_ORDER) else 99,
                             -int(r["条款数"] or 0), r["法规标题"]))
    for i, r in enumerate(rows, 1):
        r["序号"] = i

    os.makedirs(DATA, exist_ok=True)
    tmp = OUT_CSV + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=HEADERS, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow(r)
    os.replace(tmp, OUT_CSV)

    print("全量索引已生成：%s" % os.path.relpath(OUT_CSV, ROOT))
    print("  写入 %d 行｜官方现行有效 %d 部｜用时 %.1f 秒"
          % (len(rows), official_total, time.time() - t0))
    if unmatched:
        print("  ！有 %d 个文件在官方目录里找不到同名条目（已标「待核」）：" % len(unmatched))
        for u in unmatched[:10]:
            print("    " + u)
    return 0


if __name__ == "__main__":
    sys.exit(main())
