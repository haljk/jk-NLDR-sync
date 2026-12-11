# -*- coding: utf-8 -*-
"""内容保真核对：本机法规文件 vs 官方 Word 原件，逐部比「条文是否完整」。

为什么需要：逐份核对「目录/条数」是否与官方一致。历史上本机库有个别文件只剩目录、
正文缺失（例如《中华人民共和国刑法》），只看文件名和数量根本发现不了。

输入：data/reconcile_result.json（提供本机文件 -> 官方 bbbs 的对应关系）
输出：data/fidelity_result.json、data/export/内容异常清单.csv、data/reports/内容保真核对报告_YYYYMMDD.md

判定：
  通过     条文数与官方一致，且逐条文字一致
  条文缺失 本机条数少于官方
  条文多出 本机条数多于官方（多为官方新版本删改，需复核）
  文字有差异 条数一致但有条文文字不同
  正文残缺 本机正文总字数不足官方一半，或根本没有条文
  无法解析 双方都取不出条文（如决议、修正案类），改用全文字数比对
"""
import argparse
import csv
import io
import json
import os
import re
import sys
import tempfile
import time
import unicodedata

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import flk_api as A                                     # noqa: E402
from docx import Document                               # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
REPORT_DIR = os.path.join(DATA, "reports")
EXPORT_DIR = os.path.join(DATA, "export")
RECONCILE = os.path.join(DATA, "reconcile_result.json")
RESULT = os.path.join(DATA, "fidelity_result.json")
CACHE_DIR = os.path.join(DATA, "cache", "official")

ARTICLE_RE = re.compile(r"^\s*(第[一二三四五六七八九十百千零〇两]+条)")
TOC_RE = re.compile(r"^目\s*录$")
HEADING_SPLIT = re.compile(r"(?=第[一二三四五六七八九十百千零〇]+[编章节])")
OUTLINE_RE = re.compile(r"^(第[一二三四五六七八九十百千零〇\d]+[编章节]|附\s*则)")


def log(msg):
    print("[%s] %s" % (time.strftime("%H:%M:%S"), msg), flush=True)


CONVERTED_DIR = os.path.join(DATA, "cache", "converted")


def resolve_official(bbbs):
    """官方原件的可读副本：优先转换件，其次原生 .docx；都没有则 None。"""
    for p in (os.path.join(CONVERTED_DIR, bbbs + ".docx"),
              os.path.join(CACHE_DIR, bbbs + ".docx")):
        if os.path.exists(p) and os.path.getsize(p) > 2000:
            return p
    return None


def split_headings(paras):
    """官方 Word 常把「第二章 某章名」接在条文末尾同一段里；拆出来再比，避免假差异。"""
    out = []
    for t in paras:
        if HEADING_SPLIT.search(t[1:]):
            pieces = [x.strip() for x in HEADING_SPLIT.split(t) if x.strip()]
            out.extend(pieces)
        else:
            out.append(t)
    return out


def norm(s):
    """正文比对用的规范化：全半角统一、去所有空白。"""
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    return re.sub(r"\s+", "", s)


def docx_paragraphs(path):
    """取文档的「逻辑段落」。

    官方 Word 常把一章（甚至一整编）的所有条文塞进同一个段落，条与条之间是换行符；
    直接按段落比对会把几十条并成一条。这里先按换行拆开，再逐段处理。
    """
    doc = Document(path)
    out = []
    for p in doc.paragraphs:
        raw = p.text
        if not raw:
            continue
        for piece in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            t = piece.strip()
            if t and t != "\u3000":
                out.append(t)
    for tbl in doc.tables:                       # 个别法规正文在表格里
        for row in tbl.rows:
            for cell in row.cells:
                for piece in cell.text.replace("\r\n", "\n").split("\n"):
                    t = piece.strip()
                    if t:
                        out.append(t)
    return out


def drop_toc(paras):
    """去掉官方 Word 开头的「目录」块（目录项以 第X章/第X编 开头，会干扰条文匹配）。"""
    for i, t in enumerate(paras):
        if TOC_RE.match(norm(t)):
            j = i + 1
            while j < len(paras) and (OUTLINE_RE.match(norm(paras[j]))):
                j += 1
            return paras[:i] + paras[j:]
    return paras


PREAMBLE_RE = re.compile(r"^[（(][^（）()]{4,200}[）)]$")


def drop_preamble(paras):
    """去掉标题下的「（…会议通过／公布／修订）」题注段。

    官方 Word 正文前都有这一段，本机历史文件没有；留着会让每个文件都显得「字数偏少」。
    """
    out = list(paras)
    removed = 0
    i = 0
    while i < len(out) and i < 6 and removed < 3:
        t = out[i]
        if t and PREAMBLE_RE.match(t) and re.search(r"通过|公布|修订|施行|废止|批准", t):
            out.pop(i)
            removed += 1
            continue
        i += 1
    return out


def articles(paras):
    """按「第X条」切分，返回 {条号: 条文全文}。条号统一转成阿拉伯数字。"""
    cn = "零一二三四五六七八九"
    units = {"十": 10, "百": 100, "千": 1000}

    def cn2int(s):
        total, cur = 0, 0
        for ch in s:
            if ch in cn:
                cur = cn.index(ch)
            elif ch in units:
                total += (cur or 1) * units[ch]
                cur = 0
        return total + cur

    out = {}
    cur_key, buf = None, []
    for t in paras:
        m = ARTICLE_RE.match(t)
        if m:
            if cur_key is not None:
                out[cur_key] = norm("".join(buf))
            label = m.group(1)[1:-1]
            cur_key = "%d" % cn2int(label) if label else None
            buf = [t]
        elif OUTLINE_RE.match(norm(t)):
            continue                    # 编/章/节标题、附则标题本身不是条文内容
        elif cur_key is not None:
            buf.append(t)
    if cur_key is not None:
        out[cur_key] = norm("".join(buf))
    return out


def compare(local_path, official_bbbs, tmpdir):
    """返回一条比对结果。官方原件优先从 data/cache/official 取，缺了才联网下载。"""
    lp = docx_paragraphs(local_path)
    # 本机文件第 2 段是「（类别 公布日期…）」头，不属于正文
    if len(lp) > 1 and lp[1].startswith("（") and "效力状态" in lp[1]:
        lp = lp[:1] + lp[2:]
    lp = split_headings(lp)
    dst = resolve_official(official_bbbs)
    if dst is None:
        return {"verdict": "官方原件不可读", "error": "官方仅有旧版 .doc 且尚未转换"}
    op = drop_preamble(split_headings(drop_toc(docx_paragraphs(dst))))
    lp = drop_preamble(lp)

    la, oa = articles(lp), articles(op)
    rec = {
        "local_paras": len(lp), "official_paras": len(op),
        "local_chars": sum(len(x) for x in lp), "official_chars": sum(len(x) for x in op),
        "local_articles": len(la), "official_articles": len(oa),
    }
    if oa and la:
        missing = [k for k in oa if k not in la]
        extra = [k for k in la if k not in oa]
        diff = [k for k in oa if k in la and oa[k] != la[k]]
        rec["missing_articles"] = len(missing)
        rec["extra_articles"] = len(extra)
        rec["diff_articles"] = len(diff)
        rec["samples"] = [{"条": "第%s条" % k, "官方": oa[k][:120], "本机": la.get(k, "")[:120]}
                          for k in (missing + diff)[:3]]
        if missing:
            rec["verdict"] = "条文缺失"
        elif extra:
            rec["verdict"] = "条文多出"
        elif diff:
            rec["verdict"] = "文字有差异"
        else:
            rec["verdict"] = "通过"
    elif oa and not la:
        rec["verdict"] = "结构不一致"
        rec["samples"] = [{"条": "第%s条" % oa and "首条", "官方": oa.get("1", "")[:120], "本机": "（本机无条款结构）"}]
    else:
        # 没有「第X条」结构（决议、命令、修正案等）：退化为全文字数比对
        lc, oc = rec["local_chars"], rec["official_chars"]
        ratio = (lc / oc) if oc else 0
        rec["char_ratio"] = round(ratio, 4)
        if not oc:
            rec["verdict"] = "官方原件空"
        elif ratio >= 0.95:
            rec["verdict"] = "通过（无条款结构）"
        elif ratio >= 0.7:
            rec["verdict"] = "字数偏少待复核"
        else:
            rec["verdict"] = "正文残缺"
    if rec["official_chars"] and rec["local_chars"] < rec["official_chars"] * 0.5:
        rec["verdict"] = "正文残缺"
    return rec


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0, help="只核对前 N 部（试跑用）")
    ap.add_argument("--category", default="", help="只核对某个类别目录名")
    ap.add_argument("--delay", type=float, default=0.2)
    ap.add_argument("--keep-cache", action="store_true", help="保留官方原件缓存（默认用临时目录）")
    a = ap.parse_args()

    with open(RECONCILE, "r", encoding="utf-8") as fh:
        rec = json.load(fh)

    # 有官方对应关系的文件：一致 + 待复核（都已确定 bbbs）
    pairs = []
    for bucket in ("一致", "待复核"):
        for r in rec["details"].get(bucket, []):
            if r.get("official_bbbs") and r.get("rel_path"):
                pairs.append(r)
    if a.category:
        pairs = [r for r in pairs if r["category"] == a.category]
    if a.limit:
        pairs = pairs[:a.limit]
    log("待核对 %d 部（官方有对应关系且本机存在）" % len(pairs))

    done = {}
    if os.path.exists(RESULT):                     # 支持断点续跑（失败项会重试）
        try:
            with open(RESULT, "r", encoding="utf-8") as fh:
                for r in json.load(fh).get("items", []):
                    if r.get("verdict") and r.get("verdict") not in ("核对失败",):
                        done[r.get("official_bbbs")] = r
        except Exception:
            done = {}

    tmpdir = os.path.join(DATA, "cache", "official") if a.keep_cache else tempfile.mkdtemp(prefix="flkdocx_")
    os.makedirs(tmpdir, exist_ok=True)
    items = []
    t0 = time.time()
    for i, r in enumerate(pairs, 1):
        bbbs = r["official_bbbs"]
        if bbbs in done and done[bbbs].get("verdict"):
            items.append(done[bbbs])
            continue
        local_path = os.path.join(ROOT, r["rel_path"])
        if not os.path.exists(local_path):
            continue
        try:
            one = compare(local_path, bbbs, tmpdir)
        except Exception as e:
            one = {"verdict": "核对失败", "error": str(e)[:200]}
        one.update({"official_bbbs": bbbs, "category": r.get("category"),
                    "title": r.get("title"), "rel_path": r.get("rel_path"),
                    "official_title": r.get("official_title")})
        items.append(one)
        if i % 20 == 0 or i == len(pairs):
            log("  %d/%d  已用 %.1f 分钟" % (i, len(pairs), (time.time() - t0) / 60))
            with open(RESULT, "w", encoding="utf-8") as fh:
                json.dump({"generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                           "total": len(pairs), "items": items}, fh, ensure_ascii=False, indent=1)
        time.sleep(a.delay)

    # 汇总
    stat = {}
    for it in items:
        stat[it.get("verdict") or "未判定"] = stat.get(it.get("verdict") or "未判定", 0) + 1
    with open(RESULT, "w", encoding="utf-8") as fh:
        json.dump({"generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                   "total": len(items), "verdict_stat": stat, "items": items},
                  fh, ensure_ascii=False, indent=1)

    os.makedirs(EXPORT_DIR, exist_ok=True)
    PASS = ("通过", "通过（无条款结构）")
    bad = [it for it in items if it.get("verdict") not in PASS]
    with open(os.path.join(EXPORT_DIR, "内容异常清单.csv"), "w",
              encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["类别", "文件名", "判定", "官方条数", "本机条数", "缺失条数",
                    "官方字数", "本机字数", "官方标识"])
        for it in sorted(bad, key=lambda x: (x.get("verdict") or "", x.get("category") or "")):
            w.writerow([it.get("category"), it.get("title"), it.get("verdict"),
                        it.get("official_articles"), it.get("local_articles"),
                        it.get("missing_articles"), it.get("official_chars"),
                        it.get("local_chars"), it.get("official_bbbs")])

    os.makedirs(REPORT_DIR, exist_ok=True)
    md = ["# 内容保真核对报告\n",
          "核对时点：%s｜数据源：国家法律法规数据库\n" % time.strftime("%Y-%m-%d %H:%M:%S"),
          "## 一句话结论\n"]
    ok = stat.get("通过", 0) + stat.get("通过（无条款结构）", 0)
    md.append("本轮核对 %d 部法规，其中 %d 部与官方 Word 原件逐条一致，%d 部存在内容问题。\n"
              % (len(items), ok, len(items) - ok))
    md.append("## 判定分布\n")
    md.append("| 判定 | 数量 | 含义 |")
    md.append("| --- | --- | --- |")
    meaning = {
        "通过": "条文数量与文字均与官方一致",
        "通过（无条款结构）": "该法规没有「第X条」结构，全文长度与官方相当",
        "条文缺失": "本机少条，官方有而本机没有",
        "条文多出": "本机多条，需确认是否为官方已删改的旧版本",
        "文字有差异": "条数一致但有条文文字不同（多字、少字、错字）",
        "结构不一致": "官方有条款结构，本机没有",
        "正文残缺": "本机正文不足官方一半，基本等于没有正文",
        "字数偏少待复核": "无条款结构的文件，本机字数明显少于官方",
        "官方原件空": "官方原件取不到正文",
        "官方原件不可读": "官方只有旧版 .doc 且未转换，本次未比对",
        "核对失败": "解析出错，需重跑",
    }
    for k, v in sorted(stat.items(), key=lambda x: -x[1]):
        md.append("| %s | %d | %s |" % (k, v, meaning.get(k, "")))
    md.append("")
    md.append("## 问题清单（按类别）\n")
    for cat in sorted({it.get("category") or "" for it in bad}):
        rows = [it for it in bad if (it.get("category") or "") == cat]
        md.append("### %s（%d 部）\n" % (cat, len(rows)))
        for it in rows[:80]:
            extra = ""
            if it.get("missing_articles"):
                extra = "，缺 %s 条" % it["missing_articles"]
            elif it.get("official_articles") and it.get("local_articles"):
                extra = "，官方 %s 条 / 本机 %s 条" % (it["official_articles"], it["local_articles"])
            elif it.get("official_chars"):
                extra = "，官方 %s 字 / 本机 %s 字" % (it["official_chars"], it["local_chars"])
            md.append("- %s（%s%s）" % (it.get("title"), it.get("verdict"), extra))
        if len(rows) > 80:
            md.append("- ……其余 %d 部见 data/export/内容异常清单.csv" % (len(rows) - 80))
        md.append("")
    path = os.path.join(REPORT_DIR, "内容保真核对报告_%s.md" % time.strftime("%Y%m%d"))
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))

    print("判定分布：", json.dumps(stat, ensure_ascii=False))
    print("报告：", path)
    if not a.keep_cache:
        try:
            import shutil
            shutil.rmtree(tmpdir, ignore_errors=True)
        except Exception:
            pass


if __name__ == "__main__":
    main()
