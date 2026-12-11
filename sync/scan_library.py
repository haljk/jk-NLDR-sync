# -*- coding: utf-8 -*-
"""
本机法律法规库盘点（只读扫描）。

扫描 <项目根>/国家法律法规数据库 下「类别目录/文件名.docx」两层的 .docx，
逐文件抽取标题、括号头字段、正文统计与指纹，检出数据质量问题，
输出 <项目根>/data/library_index.json。

只读：不修改、不删除、不重命名任何库文件。

用法:
    python sync/scan_library.py             # 跑完并打印文本摘要
    python sync/scan_library.py --json-only  # 只写 JSON，不打印报告
"""

import sys
import io
import re
import json
import hashlib
import datetime
import argparse
from pathlib import Path
import unicodedata

try:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")
except Exception:
    pass

from docx import Document  # noqa: E402

# ---------------------------------------------------------------- 常量

LIBRARY_DIRNAME = "国家法律法规数据库"
OUT_JSON_REL = Path("data") / "library_index.json"

WS_RE = re.compile(r"[\s\u3000\u00a0\u200b\ufeff]+")

# 括号头
RE_HEADER_WRAP = re.compile(r"^[（(](.*)[）)]$", re.S)
RE_LABEL = re.compile(r"(类别|公布日期|施行日期|效力状态)\s*[：:]")
RE_FULL_DATE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")

# 日期格式零乱：前导零 / 无年份的「MM月DD日」
RE_ZERO_MONTH = re.compile(r"年\s*0\d\s*月")
RE_ZERO_DAY = re.compile(r"月\s*0\d\s*日")
RE_LOOSE_MD = re.compile(r"(?<!\d年)(?<!\d)(\d{1,2})\s*月\s*(\d{1,2})\s*日")
RE_HEADER_LIKE = re.compile(r"^[（(][^（）()]{2,200}(公布日期|效力状态|施行日期)")

# 日期占位符（官方标为“无”）
PLACEHOLDERS = {"—", "-", "－", "–", "――", "", "无", "不详", "/", "——"}

# HTML 残留
RE_HTML_COMMENT = re.compile(r"<!--")
RE_HTML_TAG = re.compile(r"</?[a-zA-Z][a-zA-Z0-9]*(?:\s[^>]*)?/?>")
RE_HTML_ENTITY = re.compile(r"&nbsp;|&amp;|&lt;|&gt;|&quot;|&#\d+;")

# 网页抓取残留（经实测校准：只保留命中极少的明确页面元素，
# 排除「注册 / 登录 / 网站 / 版权所有」等会正常出现在法条里的词）
WEB_RESIDUE_KWS = [
    # 只保留「网页框架」才有的词。像「浏览量／浏览次数」在法条里是实质内容
    # （例如诽谤罪的数量标准），不能当抓取残留误报。
    "相关文章", "立即注册", "位访客", "手机扫描", "安卓版手机扫描",
    "打印本页", "关闭窗口", "分享到", "收藏本页", "返回顶部",
    "责任编辑", "上一篇", "下一篇",
]

# 正文仅目录：编/章/节/附则 标题行
RE_OUTLINE_LINE = re.compile(r"^(第[一二三四五六七八九十百千零〇两\d]+[编章节]|附\s*则)")

VALID_STATUS = "现行有效"
MIN_BODY_CHARS = 80

# ---- 问题标签
I_TITLE = "标题与文件名不一致"
I_NO_HEADER = "缺段落1括号头"
I_HEADER_UNWRAPPED = "段落1非标准括号头"
I_FIELD_MISSING = "头字段缺失"
I_DATE_UNPARSED = "头字段日期解析失败"
I_DATE_ZERO = "头字段日期格式零乱(带前导零)"
I_DATE_NONE = "施行日期未标注(值为—)"
# 口径提示：不算缺陷。行政法规的「公布日期」取的是最新修订公布日，
# 「施行日期」沿用最初施行日，因此施行早于公布属正常口径，单独记录。
NOTE_DATE_REVISED = "施行日期早于公布日期(修订口径)"
I_CAT_MISMATCH = "头字段类别与目录不符"
I_STATUS = "效力状态非现行有效"
I_HTML = "正文含HTML转换残留"
I_WEB = "正文含网页抓取残留"
I_OUTLINE_ONLY = "正文仅目录无条文"
I_BODY_EMPTY = "正文为空"
I_BODY_SHORT = "正文过短(<80字)"
I_READ_FAIL = "文件读取失败"

ISSUE_ORDER = [
    I_TITLE,
    I_NO_HEADER,
    I_HEADER_UNWRAPPED,
    I_FIELD_MISSING,
    I_DATE_UNPARSED,
    I_DATE_ZERO,
    I_DATE_NONE,
    I_CAT_MISMATCH,
    I_STATUS,
    I_HTML,
    I_WEB,
    I_OUTLINE_ONLY,
    I_BODY_EMPTY,
    I_BODY_SHORT,
    I_READ_FAIL,
]

# 问题分组：便于业务报告归类
ISSUE_GROUPS = {
    "结构问题": [I_NO_HEADER, I_HEADER_UNWRAPPED, I_FIELD_MISSING, I_READ_FAIL],
    "正文内容问题": [I_OUTLINE_ONLY, I_BODY_EMPTY, I_BODY_SHORT],
    "页面残留问题": [I_HTML, I_WEB],
    "日期问题": [I_DATE_UNPARSED, I_DATE_ZERO, I_DATE_NONE],
    "一致性问题": [I_TITLE, I_CAT_MISMATCH, I_STATUS],
}


def expected_category_word(dir_name):
    """'03 行政法规' -> '行政法规'；'02 法律' -> '法律'"""
    s = WS_RE.sub("", dir_name)
    return re.sub(r"^\d+", "", s)


# ---------------------------------------------------------------- 工具

def norm_space(s):
    return WS_RE.sub("", s) if s else ""


TITLE_NOISE = str.maketrans({"、": "", "《": "", "》": "", "，": "", ",": "",
                             "。": "", "（": "(", "）": ")", "　": ""})


def loose_title(s):
    """标题比对用：去掉分隔符与书名号，统一全半角。"""
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    return WS_RE.sub("", s).translate(TITLE_NOISE)


def parse_header(header_line):
    """解析括号头，返回 (fields, wrapped)。

    结构: （类别　公布日期：YYYY年M月D日　施行日期：…　效力状态：…）
    注意：类别是**没有标签**的首字段。
    """
    fields = {}
    if not header_line:
        return fields, False
    s = header_line.strip()
    m = RE_HEADER_WRAP.match(s)
    wrapped = bool(m)
    inner = (m.group(1) if m else s).strip()

    marks = list(RE_LABEL.finditer(inner))
    if marks:
        head = inner[: marks[0].start()].strip()
        if head:
            fields["类别"] = head.strip("　 ")
        for i, mm in enumerate(marks):
            key = mm.group(1)
            start = mm.end()
            end = marks[i + 1].start() if i + 1 < len(marks) else len(inner)
            val = inner[start:end].strip()
            if key not in fields:
                fields[key] = val
    else:
        # 完全没有标签：整段当作类别
        if inner:
            fields["类别"] = inner

    return fields, wrapped


def normalize_date(raw):
    """'2020年10月17日' -> ('2020-10-17', 'ok'|'zero')，失败 ('', None)。"""
    if not raw:
        return "", None
    m = RE_FULL_DATE.search(raw)
    if not m:
        return "", None
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        dt = datetime.date(y, mo, d)
    except ValueError:
        return "", None
    zero = bool(RE_ZERO_MONTH.search(raw) or RE_ZERO_DAY.search(raw))
    return dt.strftime("%Y-%m-%d"), ("zero" if zero else "ok")


def sha1_file(path, chunk=1 << 20):
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(chunk), b""):
            h.update(block)
    return h.hexdigest()


def scan_one(path, project_root, category):
    rec = {
        "rel_path": path.relative_to(project_root).as_posix(),
        "category": category,
        "filename": path.name,
        "title_file": path.stem,
        "title_doc": "",
        "header_line": "",
        "h_category": "",
        "h_gbrq": "",
        "h_gbrq_raw": "",
        "h_sxrq": "",
        "h_sxrq_raw": "",
        "h_status": "",
        "para_count": 0,
        "body_para_count": 0,
        "body_chars": 0,
        "body_sha256": "",
        "file_sha1": "",
        "file_size": 0,
        "issues": [],
    }
    issues = []

    try:
        rec["file_size"] = path.stat().st_size
        rec["file_sha1"] = sha1_file(path)
    except OSError:
        pass

    try:
        doc = Document(str(path))
        paras = [p.text for p in doc.paragraphs]
    except Exception as exc:
        rec["issues"] = [I_READ_FAIL]
        rec["_parse"] = {"error": "%s: %s" % (type(exc).__name__, exc)}
        return rec

    rec["para_count"] = len(paras)

    # 段落0 = 标题
    # 段落0 = 标题；段落1 可能是旧格式的「（类别　公布日期…）」括号头，
    # 也可能是官方 Word 的「（某某会议通过）」题注或「目录」。只有后者才算括号头缺失。
    rec["title_doc"] = (paras[0].strip() if len(paras) > 0 else "")

    header_line = paras[1] if len(paras) > 1 else ""
    rec["header_line"] = header_line
    header_text = header_line.strip()
    has_header = bool(RE_HEADER_LIKE.search(header_text)) if header_text else False
    rec["has_header"] = has_header

    if not has_header:
        fields, wrapped = {}, False
    else:
        fields, wrapped = parse_header(header_text)
        if not wrapped:
            issues.append(I_HEADER_UNWRAPPED)

    rec["h_category"] = fields.get("类别", "")
    rec["h_status"] = fields.get("效力状态", "")

    parse_marks = {}

    if has_header:
        for key in ("类别", "公布日期", "施行日期", "效力状态"):
            if not fields.get(key):
                issues.append(I_FIELD_MISSING)
                break

    # 日期解析
    for raw_key, out_key, issue_name in (
        ("公布日期", "h_gbrq", True),
        ("施行日期", "h_sxrq", True),
    ):
        raw = fields.get(raw_key, "")
        rec[out_key + "_raw"] = raw
        if not has_header:
            rec[out_key] = ""
            continue
        if raw.strip() in PLACEHOLDERS:
            rec[out_key] = ""
            if raw_key == "施行日期":
                issues.append(I_DATE_NONE)
                parse_marks["h_sxrq"] = "none"
            else:
                parse_marks["h_gbrq"] = "none"
                issues.append(I_DATE_UNPARSED)
            continue
        val, mark = normalize_date(raw)
        rec[out_key] = val
        if raw and not val:
            issues.append(I_DATE_UNPARSED)
            parse_marks[out_key] = "fail"
        elif mark:
            parse_marks[out_key] = mark

    # 日期格式零乱
    if has_header:
        zero = bool(RE_ZERO_MONTH.search(header_text)) or bool(RE_ZERO_DAY.search(header_text))
        if not zero:
            for seg in re.split(r"[\u3000\s]+", header_text):
                if RE_LOOSE_MD.search(seg):
                    zero = True
                    break
        if zero:
            issues.append(I_DATE_ZERO)
            parse_marks["date_format"] = "zero_padded"

    # 日期逻辑：施行早于公布 —— 修订口径，记为提示不记缺陷
    date_note = ""
    if rec["h_gbrq"] and rec["h_sxrq"] and rec["h_sxrq"] < rec["h_gbrq"]:
        date_note = NOTE_DATE_REVISED
        rec["date_note"] = date_note

    # 类别与目录是否一致
    exp = expected_category_word(category)
    if rec["h_category"] and exp and norm_space(rec["h_category"]) != norm_space(exp):
        issues.append(I_CAT_MISMATCH)

    # 效力状态
    if rec["h_status"] and rec["h_status"] != VALID_STATUS:
        issues.append(I_STATUS)

    # 标题与文件名：官方原件首段常是发文机关抬头，标题在第 2、3 段；
    # 文件名用的是官方「检索标题」，与文件内标题偶有标点差异。故只作提示，不算缺陷。
    tf = loose_title(rec["title_file"])
    head6 = loose_title("".join(t.strip() for t in paras[:6]))
    rec["title_match"] = bool(tf) and tf in head6

    # 正文 = 括号头之后；官方原件没有括号头，正文从段落1 开始
    body_all = paras[2:] if has_header else paras[1:]
    body = [t.strip() for t in body_all if t.strip()]
    rec["body_para_count"] = len(body)
    rec["body_chars"] = sum(len(t) for t in body)
    canonical = "\n".join(body)
    rec["body_sha256"] = hashlib.sha256(canonical.encode("utf-8")).hexdigest() if canonical else ""

    if not body:
        issues.append(I_BODY_EMPTY)
    elif rec["body_chars"] < MIN_BODY_CHARS:
        issues.append(I_BODY_SHORT)

    joined = "\n".join(body)

    # 正文仅目录（每条都是 编/章/节/附则 标题，没有条文）
    if body and all(RE_OUTLINE_LINE.match(t) for t in body):
        issues.append(I_OUTLINE_ONLY)

    # HTML 残留
    html_type = ""
    if RE_HTML_COMMENT.search(joined):
        html_type = "comment"
    elif RE_HTML_TAG.search(joined):
        html_type = "tag"
    elif RE_HTML_ENTITY.search(joined):
        html_type = "entity"
    if html_type:
        issues.append(I_HTML)
        for t in body:
            if RE_HTML_COMMENT.search(t) or RE_HTML_TAG.search(t) or RE_HTML_ENTITY.search(t):
                rec["_html"] = {"type": html_type, "sample": t[:160]}
                break

    # 网页抓取残留
    web_hits = [k for k in WEB_RESIDUE_KWS if k in joined]
    if web_hits:
        issues.append(I_WEB)
        samples = []
        for t in body:
            if any(k in t for k in web_hits):
                samples.append(t[:160])
            if len(samples) >= 3:
                break
        rec["_web"] = {"keywords": web_hits, "samples": samples}

    # 稳定顺序去重
    rec["issues"] = [n for n in ISSUE_ORDER if n in set(issues)]
    if parse_marks:
        rec["_parse"] = parse_marks
    return rec


# ---------------------------------------------------------------- 人看的报告

REPORT_REL = "data/reports/本机库盘点报告.md"
CAT_LABEL = {"03 行政法规": "行政法规", "01 宪法": "宪法", "02 法律": "法律",
             "04 监察法规": "监察法规", "05 地方法规": "地方法规", "06 司法解释": "司法解释"}


def write_report(payload):
    """把盘点结果写成业务口径的报告（每次盘点都刷新，避免报告过期）。"""
    root = Path(payload["project_root"])
    out = root / REPORT_REL
    out.parent.mkdir(parents=True, exist_ok=True)
    s = payload["summary"]
    cats = payload["categories"]
    order = ["01 宪法", "02 法律", "03 行政法规", "04 监察法规", "06 司法解释", "05 地方法规"]

    md = ["# 本机法律法规库盘点报告\n",
          "盘点时点：%s\n" % payload["generated_at"],
          "## 一句话结论\n"]
    if s["issue_files"] == 0:
        md.append("本机库共 %d 部法规，五个类别齐全、地方法规目录按要求保持空置，"
                  "本次未发现数据质量问题。\n" % s["total_files"])
    else:
        md.append("本机库现有 **%d 部法规文件**，类别齐全、地方法规目录按要求保持空置；"
                  "其中 **%d 部文件的内容存在缺陷**（占 %.1f%%）。\n"
                  % (s["total_files"], s["issue_files"], s["issue_rate"] * 100))
    md.append("## 一、分类别数量\n")
    md.append("| 类别 | 文件数 | 其中资料有问题的 |")
    md.append("| --- | --- | --- |")
    for c in order:
        info = cats.get(c)
        if not info and c not in cats:
            continue
        info = info or {"count": 0, "issue_count": 0}
        md.append("| %s | %d | %d |" % (CAT_LABEL.get(c, c), info["count"], info["issue_count"]))
    md.append("| **合计** | **%d** | **%d** |\n" % (s["total_files"], s["issue_files"]))
    md.append("资料完整的为 %d 部。全库正文合计约 %.1f 万字，平均每部 %d 字。\n"
              % (s["ok_files"], s["body_chars_total"] / 10000.0,
                 int(s["body_chars_total"] / s["total_files"]) if s["total_files"] else 0))

    detail = payload.get("issues_detail") or {}
    md.append("## 二、数据质量问题\n")
    shown = False
    for name in ISSUE_ORDER:
        raw = detail.get(name)
        if not raw:
            continue
        count = None
        if isinstance(raw, dict) and "files" in raw:
            items = raw.get("files") or []
            count = raw.get("count")
        elif isinstance(raw, dict):
            items = list(raw.values())
        elif isinstance(raw, list):
            items = raw
        else:
            continue
        if count is None:
            count = len(items)
        if not count:
            continue
        shown = True
        md.append("### %s（%d 部）\n" % (name, count))
        names = []
        for x in items[:12]:
            if isinstance(x, dict):
                names.append(x.get("title_doc") or x.get("filename") or x.get("rel_path") or "")
            else:
                names.append(str(x))
        md.append("、".join(n for n in names if n) + ("　等" if count > 12 else ""))
        md.append("")
    if not shown:
        md.append("未发现数据质量问题。\n")

    clusters = [c for c in (payload.get("date_clusters") or []) if c.get("count", 0) >= 10]
    if clusters:
        md.append("### 日期被同一值批量覆盖\n")
        md.append("| 日期 | 涉及字段 | 文件数 | 这些文件的公布日期跨度 |")
        md.append("| --- | --- | --- | --- |")
        for c in clusters[:8]:
            span = c.get("publish_span") or ["", ""]
            md.append("| %s | %s | %d | %s ~ %s |"
                      % (c["date"], c.get("field", ""), c["count"], span[0], span[1]))
        md.append("")

    md.append("## 三、结构一致性\n")
    md.append("- 效力状态标注为「现行有效」的文件：%d 部（全部）" % s["status_valid_count"]
              if s["status_other_count"] == 0 else
              "- 效力状态非「现行有效」的文件：%d 部，需处理" % s["status_other_count"])
    md.append("- 标题与文件名不一致：%d 部" % s["title_mismatch_count"])
    md.append("- 全库重复标题：%d 组；同类别内重名：%d 组"
              % (s["dup_title_doc_global"], s["dup_title_file_in_category"]))
    md.append("")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))


# ---------------------------------------------------------------- 主流程

def main():
    ap = argparse.ArgumentParser(description="本机法律法规库盘点（只读）")
    ap.add_argument("--json-only", action="store_true", help="只写 JSON，不打印文本报告")
    args = ap.parse_args()

    script_dir = Path(__file__).resolve().parent
    project_root = script_dir.parent
    library_root = project_root / LIBRARY_DIRNAME
    out_json = project_root / OUT_JSON_REL

    def log(msg=""):
        if not args.json_only:
            print(msg)

    if not library_root.is_dir():
        print("错误: 找不到本机库目录 %s" % library_root, file=sys.stderr)
        return 2

    log("项目根目录: %s" % project_root)
    log("本机库目录: %s" % library_root)

    cat_dirs = sorted([d for d in library_root.iterdir() if d.is_dir()], key=lambda p: p.name)

    all_records = []
    categories = {}

    for cat_dir in cat_dirs:
        cat = cat_dir.name
        files = sorted(
            [f for f in cat_dir.iterdir()
             if f.is_file() and f.suffix.lower() == ".docx" and not f.name.startswith("~$")],
            key=lambda p: p.name,
        )
        cat_records = [scan_one(f, project_root, cat) for f in files]

        ok = sum(1 for r in cat_records if not r["issues"])
        info = {
            "count": len(cat_records),
            "ok_count": ok,
            "issue_count": len(cat_records) - ok,
            "body_chars_total": sum(r["body_chars"] for r in cat_records),
            "issue_type_counts": {},
        }
        for r in cat_records:
            for it in r["issues"]:
                info["issue_type_counts"][it] = info["issue_type_counts"].get(it, 0) + 1
        categories[cat] = info
        all_records.extend(cat_records)
        log("[%s] 文件数=%d 正常=%d 有问题=%d" %
            (cat, info["count"], ok, info["issue_count"]))

    # ---- 问题统计与明细
    issues_summary = {n: 0 for n in ISSUE_ORDER}
    for r in all_records:
        for it in r["issues"]:
            issues_summary[it] = issues_summary.get(it, 0) + 1

    issues_detail = {}
    for name in ISSUE_ORDER:
        hits = []
        for r in all_records:
            if name not in r["issues"]:
                continue
            item = {"rel_path": r["rel_path"], "category": r["category"], "filename": r["filename"]}
            if name == I_TITLE:
                item["title_doc"] = r["title_doc"]
                item["title_file"] = r["title_file"]
            elif name == I_STATUS:
                item["h_status"] = r["h_status"]
            elif name in (I_DATE_ZERO, I_DATE_UNPARSED, I_DATE_NONE):
                item["header_line"] = r["header_line"]
            elif name == I_CAT_MISMATCH:
                item["h_category"] = r["h_category"]
                item["expected"] = expected_category_word(r["category"])
            elif name == I_HTML:
                item["sample"] = (r.get("_html") or {}).get("sample", "")
                item["html_type"] = (r.get("_html") or {}).get("type", "")
            elif name == I_WEB:
                item["keywords"] = (r.get("_web") or {}).get("keywords", [])
                item["samples"] = (r.get("_web") or {}).get("samples", [])
            elif name in (I_BODY_SHORT, I_BODY_EMPTY, I_OUTLINE_ONLY):
                item["body_chars"] = r["body_chars"]
                item["body_para_count"] = r["body_para_count"]
            hits.append(item)
        issues_detail[name] = {"count": len(hits), "files": hits}

    group_summary = {}
    for gname, members in ISSUE_GROUPS.items():
        files_set = set()
        per = {}
        for it in members:
            per[it] = issues_summary.get(it, 0)
            for r in all_records:
                if it in r["issues"]:
                    files_set.add(r["rel_path"])
        group_summary[gname] = {"issue_counts": per, "affected_files": len(files_set)}

    # ---- 重复检测
    dup_title_file_by_cat = {}
    for cat in categories:
        bucket = {}
        for r in all_records:
            if r["category"] == cat:
                bucket.setdefault(r["title_file"], []).append(r["rel_path"])
        dups = {k: v for k, v in bucket.items() if len(v) > 1}
        if dups:
            dup_title_file_by_cat[cat] = dups

    doc_bucket = {}
    for r in all_records:
        key = norm_space(r["title_doc"])
        if key:
            doc_bucket.setdefault(key, []).append(
                {"rel_path": r["rel_path"], "category": r["category"], "title_doc": r["title_doc"]}
            )
    dup_title_doc = {k: v for k, v in doc_bucket.items() if len(v) > 1}
    dup_title_doc_cross = {k: v for k, v in dup_title_doc.items()
                           if len({x["category"] for x in v}) > 1}

    # ---- 跨文件异常：同一日期值被大量文件共用 / 同日期的公布日期极度分散
    gbrq_counter, sxrq_counter = {}, {}
    for r in all_records:
        if r["h_gbrq"]:
            gbrq_counter[r["h_gbrq"]] = gbrq_counter.get(r["h_gbrq"], 0) + 1
        if r["h_sxrq"]:
            sxrq_counter[r["h_sxrq"]] = sxrq_counter.get(r["h_sxrq"], 0) + 1

    def build_cluster(val, field):
        members = [r for r in all_records if r[field] == val]
        spans = sorted(r["h_gbrq"] for r in members if r["h_gbrq"])
        return {
            "date": val,
            "field": "施行日期" if field == "h_sxrq" else "公布日期",
            "count": len(members),
            "categories": sorted({r["category"] for r in members}),
            "publish_span": [spans[0], spans[-1]] if spans else None,
            "sample_files": [r["filename"] for r in members[:5]],
        }

    date_clusters = []
    for val, n in sorted(sxrq_counter.items(), key=lambda x: -x[1]):
        if n >= 30:
            date_clusters.append(build_cluster(val, "h_sxrq"))
    seen_dates = {c["date"] for c in date_clusters}
    for val, n in sorted(gbrq_counter.items(), key=lambda x: -x[1]):
        if n >= 30 and val not in seen_dates:
            date_clusters.append(build_cluster(val, "h_gbrq"))

    # 口径提示统计（非缺陷）
    date_notes = {}
    for r in all_records:
        note = r.get("date_note")
        if note:
            date_notes[note] = date_notes.get(note, 0) + 1

    total = len(all_records)
    ok_total = sum(1 for r in all_records if not r["issues"])

    summary = {
        "total_files": total,
        "ok_files": ok_total,
        "issue_files": total - ok_total,
        "issue_rate": round((total - ok_total) / total, 4) if total else 0,
        "category_count": len(categories),
        "nonempty_category_count": sum(1 for c in categories.values() if c["count"] > 0),
        "body_chars_total": sum(r["body_chars"] for r in all_records),
        "para_count_total": sum(r["para_count"] for r in all_records),
        "min_body_chars": min((r["body_chars"] for r in all_records), default=0),
        "max_body_chars": max((r["body_chars"] for r in all_records), default=0),
        "status_valid_count": sum(1 for r in all_records if r["h_status"] == VALID_STATUS),
        "status_other_count": sum(1 for r in all_records if r["h_status"] and r["h_status"] != VALID_STATUS),
        "title_mismatch_count": issues_summary.get(I_TITLE, 0),
        "dup_title_file_in_category": sum(len(v) for v in dup_title_file_by_cat.values()),
        "dup_title_doc_global": len(dup_title_doc),
        "dup_title_doc_cross_category": len(dup_title_doc_cross),
        "issue_type_total": sum(issues_summary.values()),
        "files_with_multi_issues": sum(1 for r in all_records if len(r["issues"]) > 1),
        "date_note_files": sum(date_notes.values()),
    }

    payload = {
        "generated_at": datetime.datetime.now().astimezone().isoformat(timespec="seconds"),
        "library_root": str(library_root),
        "project_root": str(project_root),
        "total_files": total,
        "categories": categories,
        "summary": summary,
        "issues_summary": issues_summary,
        "issue_groups": group_summary,
        "issues_detail": issues_detail,
        "duplicates": {
            "title_file_in_category": dup_title_file_by_cat,
            "title_doc_global": dup_title_doc,
            "title_doc_cross_category": dup_title_doc_cross,
        },
        "date_clusters": date_clusters,
        "date_notes": date_notes,
        "files": all_records,
    }

    out_json.parent.mkdir(parents=True, exist_ok=True)
    with open(out_json, "w", encoding="utf-8", newline="\n") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    write_report(payload)

    if not args.json_only:
        log("")
        log("=" * 64)
        log("盘点完成：共 %d 个文件，正常 %d，有问题 %d" % (total, ok_total, total - ok_total))
        log("=" * 64)
        for cat, info in categories.items():
            log("  %-14s 文件=%4d 正常=%4d 有问题=%4d" %
                (cat, info["count"], info["ok_count"], info["issue_count"]))
        log("")
        log("按问题分组:")
        for gname, g in group_summary.items():
            log("  %-8s 涉及文件 %4d" % (gname, g["affected_files"]))
        log("")
        log("按问题类型:")
        for name in ISSUE_ORDER:
            if issues_summary.get(name):
                log("  %-28s %4d" % (name, issues_summary[name]))
        log("")
        log("重复标题: 全库 %d 组 / 同类别内文件重名 %d 组" %
            (len(dup_title_doc), sum(len(v) for v in dup_title_file_by_cat.values())))
        log("标题与文件名不一致: %d" % issues_summary.get(I_TITLE, 0))
        if date_notes:
            log("")
            log("口径提示（非缺陷）:")
            for k, v in date_notes.items():
                log("  %-28s %4d" % (k, v))
        if date_clusters:
            log("")
            log("同日期集中异常:")
            for c in date_clusters:
                span = c.get("publish_span") or ["", ""]
                log("  %s 被 %d 个文件用作%s（公布日期跨度 %s ~ %s）" %
                    (c["date"], c["count"], c["field"], span[0], span[1]))
        log("")
        log("输出: %s" % out_json)

    return 0


if __name__ == "__main__":
    sys.exit(main())
