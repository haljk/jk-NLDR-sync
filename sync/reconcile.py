# -*- coding: utf-8 -*-
"""本机法律法规库 x 官方现行有效目录 —— 全量核对。

输入：data/library_index.json（本机库盘点）、data/official_catalog.json（官方现行有效基线）、
      data/official_catalog_all_states.json（官方全效力状态快照，用于解释「本机多出来的」是什么）
输出：data/reconcile_result.json、data/reports/核对报告_YYYYMMDD.md、data/export/*.csv

判定口径（与 docs/数据同步策略.md 一致）：
  一致      ：标题（规范化后）命中，且公布日期一致
  待复核    ：标题命中但公布日期不一致 / 标题近似但不定
  本机缺失  ：官方现行有效有、本机没有 → 需补抓
  应予移出  ：本机有、但官方现行有效没有，且在全状态快照里状态为 已废止/已修改/尚未生效
  身份不明  ：本机有、官方两个快照都查不到 → 极可能是标题差异，需人工确认
"""
import csv
import json
import os
import re
import sys
import unicodedata

sys.stdout = __import__("io").TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
REPORT_DIR = os.path.join(DATA, "reports")
EXPORT_DIR = os.path.join(DATA, "export")

LIB_INDEX = os.path.join(DATA, "library_index.json")
CATALOG = os.path.join(DATA, "official_catalog.json")
CATALOG_ALL = os.path.join(DATA, "official_catalog_all_states.json")
RESULT = os.path.join(DATA, "reconcile_result.json")

# 本机纳入范围的类别（地方法规不参与核对，保持置空）
SCOPE = ["01 宪法", "02 法律", "03 行政法规", "04 监察法规", "06 司法解释"]

PUNCT_MAP = str.maketrans({
    "（": "(", "）": ")", "《": "<", "》": ">", "〈": "<", "〉": ">",
    "．": ".", "·": "·", "—": "-", "－": "-", "　": " ",
})


def norm_title(s):
    """标题规范化：全半角统一 -> 去空白 -> 标点统一 -> 去书名号。"""
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", str(s))
    s = re.sub(r"\s+", "", s)
    s = s.translate(PUNCT_MAP)
    s = s.replace("<", "").replace(">", "")
    return s.strip()


def loose_title(s):
    """更宽松的键：再去掉「中华人民共和国」前缀与括注。"""
    s = norm_title(s)
    s = re.sub(r"^中华人民共和国", "", s)
    s = re.sub(r"\(.*?\)$", "", s)
    return s


def norm_date(x):
    """把 2020-10-17 / 2020年10月17日 / 20201017 统一成 2020-10-17。"""
    if not x:
        return ""
    s = str(x).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r"^(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.match(r"^(\d{4})(\d{2})(\d{2})$", s)
    if m:
        return "%s-%s-%s" % (m.group(1), m.group(2), m.group(3))
    return ""


def load_json(path):
    if not os.path.exists(path):
        raise SystemExit("缺少输入文件：%s（请先跑 sync/scan_library.py 与 sync/fetch_official.py）" % path)
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def official_items(cat):
    """取官方基线条目，兼容 catalog 的单层 items 结构。"""
    items = cat.get("items") or []
    return [it for it in items if it.get("category") in SCOPE]


def build(keyfunc, items):
    d = {}
    for it in items:
        d.setdefault(keyfunc(it.get("title")), []).append(it)
    return d


def main():
    lib = load_json(LIB_INDEX)
    cat = load_json(CATALOG)
    all_states = load_json(CATALOG_ALL) if os.path.exists(CATALOG_ALL) else {"items": []}

    files = lib.get("files") or []
    files = [f for f in files if (f.get("category") or "").strip() in SCOPE]
    valid = official_items(cat)
    all_items = [it for it in (all_states.get("items") or []) if it.get("category") in SCOPE]

    by_norm = build(norm_title, valid)
    by_loose = build(loose_title, valid)
    all_by_norm = build(norm_title, all_items)
    all_by_loose = build(loose_title, all_items)

    used = set()                 # 已被匹配的官方 bbbs
    buckets = {
        "一致": [], "待复核": [], "本机缺失": [], "应予移出": [], "身份不明": [],
    }

    for f in files:
        t_file = f.get("title_doc") or f.get("filename") or ""
        t_alt = f.get("title_file") or ""
        d_local = norm_date(f.get("h_gbrq"))
        cands = []
        for key in (norm_title(t_file), norm_title(t_alt)):
            if key and key in by_norm:
                cands = by_norm[key]
                break
        if not cands:
            for key in (loose_title(t_file), loose_title(t_alt)):
                if key and key in by_loose:
                    cands = by_loose[key]
                    break
            match_kind = "近似"
        else:
            match_kind = "精确"

        if not cands:
            # 官方现行有效里没有：看全状态快照能否解释
            hist = (all_by_norm.get(norm_title(t_file)) or all_by_norm.get(norm_title(t_alt))
                    or all_by_loose.get(loose_title(t_file)) or all_by_loose.get(loose_title(t_alt))
                    or [])
            if hist:
                st = hist[0].get("sxx")
                buckets["应予移出"].append({
                    "rel_path": f.get("rel_path"), "category": f.get("category"),
                    "title": t_file, "local_gbrq": d_local,
                    "official_bbbs": hist[0].get("bbbs"), "official_title": hist[0].get("title"),
                    "official_sxx": st, "official_sxx_label": hist[0].get("sxx_label"),
                    "reason": "官方标注为「%s」，非现行有效" % (hist[0].get("sxx_label") or st),
                })
            else:
                buckets["身份不明"].append({
                    "rel_path": f.get("rel_path"), "category": f.get("category"),
                    "title": t_file, "local_gbrq": d_local,
                    "reason": "官方现行有效与全状态快照均查不到同名条目",
                })
            continue

        # 有候选：用公布日期在同名候选里挑选
        pick = None
        if len(cands) == 1:
            pick = cands[0]
        else:
            for c in cands:
                if d_local and norm_date(c.get("gbrq")) == d_local:
                    pick = c
                    break
            if pick is None:
                free = [c for c in cands if c.get("bbbs") not in used]
                pick = free[0] if free else cands[0]

        rec = {
            "rel_path": f.get("rel_path"), "category": f.get("category"),
            "title": t_file, "local_gbrq": d_local, "match": match_kind,
            "official_bbbs": pick.get("bbbs"), "official_title": pick.get("title"),
            "official_gbrq": norm_date(pick.get("gbrq")), "official_sxrq": norm_date(pick.get("sxrq")),
            "official_flxz": pick.get("flxz"),
        }
        if match_kind == "精确" and (not d_local or not norm_date(pick.get("gbrq"))
                                    or norm_date(pick.get("gbrq")) == d_local):
            buckets["一致"].append(rec)
            used.add(pick.get("bbbs"))
        else:
            rec["reason"] = ("公布日期不一致：本机 %s / 官方 %s" % (d_local or "缺", norm_date(pick.get("gbrq")) or "缺")
                             if d_local else "本机缺公布日期，无法确认版本")
            buckets["待复核"].append(rec)
            used.add(pick.get("bbbs"))

    # 官方有、本机没有
    for it in valid:
        if it.get("bbbs") in used:
            continue
        # 若同名条目已被本机某个文件占用，跳过（同一官方条目不可能对应两个文件）
        buckets["本机缺失"].append({
            "category": it.get("category"), "title": it.get("title"),
            "official_bbbs": it.get("bbbs"), "official_gbrq": norm_date(it.get("gbrq")),
            "official_sxrq": norm_date(it.get("sxrq")), "official_flxz": it.get("flxz"),
            "official_zdjg": it.get("zdjgName"),
        })

    # ------------------------------------------------------------ 汇总与落盘
    lib_count = len(files)
    official_count = len(valid)
    res = {
        "generated_at": __import__("time").strftime("%Y-%m-%d %H:%M:%S"),
        "scope": SCOPE,
        "local_files": lib_count,
        "official_valid": official_count,
        "los": {
            "一致": len(buckets["一致"]), "待复核": len(buckets["待复核"]),
            "本机缺失": len(buckets["本机缺失"]), "应予移出": len(buckets["应予移出"]),
            "身份不明": len(buckets["身份不明"]),
        },
        "category_breakdown": {},
        "details": buckets,
    }
    for c in SCOPE:
        res["category_breakdown"][c] = {
            "本机文件数": sum(1 for f in files if f.get("category") == c),
            "官方现行有效": sum(1 for it in valid if it.get("category") == c),
            "一致": sum(1 for r in buckets["一致"] if r.get("category") == c),
            "待复核": sum(1 for r in buckets["待复核"] if r.get("category") == c),
            "本机缺失": sum(1 for r in buckets["本机缺失"] if r.get("category") == c),
            "应予移出": sum(1 for r in buckets["应予移出"] if r.get("category") == c),
            "身份不明": sum(1 for r in buckets["身份不明"] if r.get("category") == c),
        }

    os.makedirs(REPORT_DIR, exist_ok=True)
    os.makedirs(EXPORT_DIR, exist_ok=True)
    with open(RESULT, "w", encoding="utf-8") as fh:
        json.dump(res, fh, ensure_ascii=False, indent=1)

    def dump_csv(name, rows, cols):
        """清单要跟本轮结论一致：没有条目就删掉旧文件，不能留着上一轮的清单误导人。"""
        path = os.path.join(EXPORT_DIR, name)
        if not rows:
            if os.path.exists(path):
                os.remove(path)
            return
        with open(path, "w", encoding="utf-8-sig", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            for r in rows:
                w.writerow(r)

    dump_csv("待补抓清单.csv", buckets["本机缺失"],
             ["category", "title", "official_gbrq", "official_sxrq", "official_flxz", "official_zdjg", "official_bbbs"])
    dump_csv("待移出清单.csv", buckets["应予移出"],
             ["category", "title", "local_gbrq", "official_sxx_label", "official_title", "official_bbbs", "rel_path", "reason"])
    dump_csv("待复核清单.csv", buckets["待复核"] + buckets["身份不明"],
             ["category", "title", "local_gbrq", "official_title", "official_gbrq", "match", "reason", "rel_path"])

    # ------------------------------------------------------------ Markdown 报告
    today = __import__("time").strftime("%Y%m%d")
    md = []
    md.append("# 本机法律法规库与官方目录核对报告（%s）\n" % today)
    md.append("数据源：国家法律法规数据库（flk.npc.gov.cn），核对时点 %s。\n" % res["generated_at"])
    md.append("核对范围：仅现行有效；不含地方法规。\n")
    md.append("## 一句话结论\n")
    gap = len(buckets["本机缺失"])
    extra = len(buckets["应予移出"])
    if gap == 0 and extra == 0 and len(buckets["待复核"]) == 0:
        md.append("本机库与官方现行有效目录完全对齐：%d 个文件全部命中，无缺失、无多余、无需复核。\n" % lib_count)
    else:
        md.append("本机库共 %d 个文件，官方现行有效共 %d 部；当前有 %d 部本机缺失需补抓、%d 个文件已非现行有效需移出、%d 项需人工复核。\n"
                  % (lib_count, official_count, gap, extra, len(buckets["待复核"]) + len(buckets["身份不明"])))
    md.append("## 分类别对照\n")
    md.append("| 类别 | 本机文件数 | 官方现行有效 | 完全一致 | 待补抓 | 待移出 | 待复核 |")
    md.append("| --- | --- | --- | --- | --- | --- | --- |")
    for c in SCOPE:
        b = res["category_breakdown"][c]
        md.append("| %s | %d | %d | %d | %d | %d | %d |" % (
            c, b["本机文件数"], b["官方现行有效"], b["一致"], b["本机缺失"], b["应予移出"],
            b["待复核"] + b["身份不明"]))
    md.append("")

    def sec(title, rows, key_desc, extra_desc=None, limit=60):
        md.append("## %s（%d 项）\n" % (title, len(rows)))
        if not rows:
            md.append("无。\n")
            return
        for r in rows[:limit]:
            line = "- %s｜%s" % (r.get("category") or "", key_desc(r))
            if extra_desc:
                line += "｜" + extra_desc(r)
            md.append(line)
        if len(rows) > limit:
            md.append("- ……其余 %d 项见 data/export 下的清单文件" % (len(rows) - limit))
        md.append("")

    sec("官方现行有效、本机缺失（需补抓）", buckets["本机缺失"],
        lambda r: r["title"],
        lambda r: "官方公布 %s / 施行 %s / %s" % (r.get("official_gbrq") or "缺",
                                                 r.get("official_sxrq") or "缺",
                                                 r.get("official_flxz") or ""))
    sec("本机已有、但已非现行有效（需移出）", buckets["应予移出"],
        lambda r: r["title"],
        lambda r: "%s（官方现状态：%s）" % (r.get("official_title") or "", r.get("official_sxx_label") or ""))
    sec("标题命中但版本/日期不一致（需复核）", buckets["待复核"],
        lambda r: r["title"],
        lambda r: "本机公布日期 %s / 官方 %s（官方标题：%s）" % (r.get("local_gbrq") or "缺",
                                                    r.get("official_gbrq") or "缺", r.get("official_title") or ""))
    sec("官方两个快照都查不到（需人工确认身份）", buckets["身份不明"],
        lambda r: r["title"],
        lambda r: "本机公布日期 %s" % (r.get("local_gbrq") or "缺"))

    md.append("## 复核口径说明\n")
    md.append("- 「完全一致」= 标题规范化后完全命中且公布日期相同，视为同一部法规的正确现行版本。")
    md.append("- 「待复核」多为同名法规存在多个版本（如修正前后），需人工确认本机保存的是否为现行版本。")
    md.append("- 「本机缺失」清单已按类别导出为 data/export/待补抓清单.csv，可直接作为补抓任务的输入。")
    md.append("")
    path = os.path.join(REPORT_DIR, "核对报告_%s.md" % today)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))

    print("本机文件数 %d ｜ 官方现行有效 %d" % (lib_count, official_count))
    print("一致 %d ｜ 待复核 %d ｜ 本机缺失 %d ｜ 应予移出 %d ｜ 身份不明 %d"
          % (len(buckets["一致"]), len(buckets["待复核"]), len(buckets["本机缺失"]),
             len(buckets["应予移出"]), len(buckets["身份不明"])))
    print("报告：", path)


if __name__ == "__main__":
    main()
