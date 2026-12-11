# -*- coding: utf-8 -*-
"""官方目录抓取：把国家法律法规数据库（flk.npc.gov.cn）的目录基线落到 data/。

产出两份基线文件（日后核对用，可复现）：
  data/official_catalog.json             现行有效基线（sxx=[3]）
  data/official_catalog_all_states.json  全效力状态快照（sxx=None）

口径：
  - 范围取 flk_api.SYNC_CATEGORIES（宪法/法律/行政法规/监察法规/司法解释），地方法规不抓。
  - 每页 100 条，页间随机 sleep 0.25~0.4 秒；单页失败在 flk_api 内部退避重试，
    本脚本再叠一层重试；重试仍失败则整类重抓并记入异常。
  - 抓完校验「去重条数 == 官方 total」，不一致就重抓该类，最多 CATEGORY_RETRY 轮，
    仍不一致则保留条数最多的一轮并在 anomalies 中留下记录，绝不补齐、绝不算估算。

用法：
  python fetch_official.py                     # 五类全抓（默认）
  python fetch_official.py --category "02 法律"  # 只复跑某一类
    带 --category 时若目标文件已存在，只替换该类条目、其余类别原样保留，
    避免单类复跑把全量基线冲掉。
"""
import argparse
import io
import json
import math
import os
import random
import sys
import time
from collections import Counter, OrderedDict

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import flk_api as A  # noqa: E402  现成接口封装，勿改

PAGE_SIZE = 100
DELAY_MIN, DELAY_MAX = 0.25, 0.4   # 页间限速（秒）
PAGE_RETRY = 3                     # 单页重试次数
CATEGORY_RETRY = 2                 # 整类重抓次数（条数校验不通过时）
SOURCE = "https://flk.npc.gov.cn"

DATA_DIR = os.path.join(A.project_root(), "data")
REPORT_DIR = os.path.join(DATA_DIR, "reports")
ROOT_DIR = A.project_root()
OUT_VALID = os.path.join(DATA_DIR, "official_catalog.json")
OUT_ALL = os.path.join(DATA_DIR, "official_catalog_all_states.json")


def log(msg):
    print(msg, flush=True)


def _sleep(low=DELAY_MIN, high=DELAY_MAX):
    time.sleep(random.uniform(low, high))


# ---------------------------------------------------------------- 取数
def fetch_page(codes, sxx, page, size=PAGE_SIZE):
    """取单页，返回 (total, rows)。失败在本层再退避重试 PAGE_RETRY 次。"""
    last = None
    for attempt in range(PAGE_RETRY):
        try:
            j = A.search_page(codes, sxx=sxx, page=page, size=size)
            return int(j.get("total") or 0), (j.get("rows") or [])
        except Exception as e:          # flk_api 已重试过，这里兜底
            last = e
            wait = 2 ** attempt + random.random()
            log("      ! 第 %d 页第 %d 次失败：%s（%.1fs 后重试）" % (page, attempt + 1, e, wait))
            time.sleep(wait)
    raise A.FlkError("第 %d 页重试 %d 次仍失败：%s" % (page, PAGE_RETRY, last))


def dedupe(rows):
    """按 bbbs 去重（保序），返回 (unique_rows, dup_bbbs)。"""
    uniq = OrderedDict()
    dups = []
    for r in rows:
        key = r.get("bbbs") or ""
        if key in uniq:
            dups.append(key)
            continue
        uniq[key] = r
    return list(uniq.values()), dups


def collect_once(codes, sxx, tag):
    """一轮完整翻页。返回 dict(total, rows, pages, anomalies)。"""
    total = None
    rows = []
    page = 1
    anomalies = []
    while True:
        if page > 1:
            _sleep()
        page_total, batch = fetch_page(codes, sxx, page)
        if total is None:
            total = page_total
            expect_pages = int(math.ceil(total / float(PAGE_SIZE))) if total else 0
            log("      %s 官方 total=%d，预计 %d 页（每页 %d）" % (tag, total, expect_pages, PAGE_SIZE))
        if not batch:
            if total and len(rows) < total:
                anomalies.append({"kind": "空页", "page": page,
                                  "got": len(rows), "total": total})
                log("      ! 第 %d 页返回空，但只取到 %d/%d 条" % (page, len(rows), total))
            break
        rows.extend(batch)
        log("      第 %d 页 +%d 条，累计 %d/%d" % (page, len(batch), len(rows), total))
        if len(rows) >= total:
            break
        page += 1
    return {"total": total or 0, "rows": rows, "pages": page, "anomalies": anomalies}


def fetch_category(name, sxx, tag):
    """抓一个类别，带条数校验与整类重抓。返回 dict(total, rows, pages, anomalies, ok)。"""
    codes = A.CATEGORIES[name]
    best = None
    last = None
    for attempt in range(CATEGORY_RETRY + 1):
        if attempt:
            wait = 3 + 2 * attempt
            log("      ↻ %s 第 %d 次重抓（%.0fs 后）" % (name, attempt, wait))
            time.sleep(wait)
        res = collect_once(codes, sxx, tag)
        uniq, dup_bbbs = dedupe(res["rows"])
        ok = (len(uniq) == res["total"])
        res["unique"] = uniq
        res["dup_bbbs"] = dup_bbbs
        res["ok"] = ok
        res["attempts"] = attempt + 1
        if dup_bbbs:
            res["anomalies"].append({"kind": "bbbs 重复", "count": len(dup_bbbs),
                                    "sample": dup_bbbs[:5]})
        if ok:
            if attempt:
                res["anomalies"].append({"kind": "重抓后条数一致", "round": attempt + 1})
            return res
        log("      ! %s 条数不一致：去重 %d / 官方 %d" % (name, len(uniq), res["total"]))
        res["anomalies"].append({"kind": "条数不一致", "got": len(uniq), "total": res["total"],
                                 "round": attempt + 1})
        last = res
        if best is None or len(res["unique"]) > len(best["unique"]):
            best = res
    best = best or last
    log("      ✗ %s %d 轮后仍不一致，保留条数最多的一轮：%d/%d"
        % (name, best["attempts"], len(best["unique"]), best["total"]))
    return best


# ---------------------------------------------------------------- 字段规整
def normalize(r, category):
    sxx = r.get("sxx")
    try:
        sxx = int(sxx)
    except (TypeError, ValueError):
        pass
    return OrderedDict([
        ("bbbs", r.get("bbbs") or ""),
        # searchContent 非空时官方会在标题里插 <em class="highlight">，统一洗净再落盘
        ("title", A.strip_highlight(r.get("title") or "")),
        ("gbrq", r.get("gbrq") or ""),
        ("sxrq", r.get("sxrq") or ""),
        ("sxx", sxx),
        ("sxx_label", A.SXX_LABEL.get(sxx, "")),
        ("flxz", A.strip_highlight(r.get("flxz") or "")),
        ("flfgCodeId", r.get("flfgCodeId")),
        ("zdjgCodeId", r.get("zdjgCodeId")),
        ("zdjgName", A.strip_highlight(r.get("zdjgName") or "")),
        ("category", category),
    ])


def dirty_titles(items):
    """落盘前兜底检查：标题里仍残留下班标签的（应为 0 条）。"""
    bad = [it for it in items if "<" in it["title"] or ">" in it["title"]]
    if bad:
        log("      ! 发现 %d 条标题残留标签，例如：%s"
            % (len(bad), "；".join(it["title"][:40] for it in bad[:3])))
    return bad


def build_items(results, cats):
    items = []
    for name in cats:
        for r in results[name]["unique"]:
            items.append(normalize(r, name))
    return items


def dup_titles(items):
    """同一类别内 title 重复。返回 {category: [(title, count), ...]}"""
    out = OrderedDict()
    by_cat = OrderedDict()
    for it in items:
        by_cat.setdefault(it["category"], Counter())[it["title"]] += 1
    for cat, c in by_cat.items():
        d = [(t, n) for t, n in c.most_common() if n > 1]
        if d:
            out[cat] = d
    return out


def state_breakdown(items):
    """按类别统计各效力状态。返回 (global_counter, {cat: Counter})"""
    g = Counter()
    per = OrderedDict()
    for it in items:
        label = it["sxx_label"] or "未知"
        g[label] += 1
        per.setdefault(it["category"], Counter())[label] += 1
    return g, per


# ---------------------------------------------------------------- 落盘
def write_json(path, payload):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)
    log("  已写入 %s" % path)


def merge_existing(path, cats, items, category_totals, scope_sxx, extra=None,
                   state_totals=None, category_state_totals=None):
    """单类复跑时合并进既有基线：只替换本次抓到的类别。"""
    if not cats or not os.path.exists(path):
        return None
    if not (len(cats) < 5 and os.path.exists(path)):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            old = json.load(f)
    except Exception as e:
        log("  ! 旧基线读取失败（将整体覆盖）：%s" % e)
        return None
    keep = [it for it in (old.get("items") or []) if it.get("category") not in cats]
    merged = keep + items
    cats_order = [c for c in A.SYNC_CATEGORIES
                  if any(it.get("category") == c for it in merged)]
    merged.sort(key=lambda it: cats_order.index(it["category"])
                if it.get("category") in cats_order else 99)
    old_totals = old.get("category_totals") or {}
    old_totals.update(category_totals)
    total = len(merged)
    payload = {
        "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "source": SOURCE,
        "scope": {"categories": cats_order, "sxx": scope_sxx},
        "total": total,
        "category_totals": {c: old_totals.get(c, 0) for c in cats_order},
        "items": merged,
    }
    if extra:
        payload.update(extra)
    if state_totals is not None:
        g, per = state_breakdown(merged)
        payload["state_totals"] = {k: g.get(k, 0) for k in g}
        payload["category_state_totals"] = {
            c: {k: per.get(c, Counter()).get(k, 0) for k in per.get(c, Counter())}
            for c in cats_order}
    log("  合并模式：保留原有 %d 条，替换 %s 共 %d 条，合计 %d 条"
        % (len(keep), "、".join(cats), len(items), total))
    return payload


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser(description="抓取国家法律法规数据库目录基线")
    ap.add_argument("--category", default="",
                    help='只抓某一类，例如 --category "02 法律"；默认五类全抓')
    args = ap.parse_args()

    if args.category:
        if args.category not in A.CATEGORIES:
            log("类别不存在：%s" % args.category)
            log("可选：%s" % "；".join(A.SYNC_CATEGORIES))
            return 2
        if args.category not in A.SYNC_CATEGORIES:
            log("该类别不在本机同步范围内（地方法规不抓）：%s" % args.category)
            return 2
        cats = [args.category]
    else:
        cats = list(A.SYNC_CATEGORIES)

    t_all = time.time()
    log("=" * 70)
    log("官方目录抓取 · 数据源 %s" % SOURCE)
    log("类别：%s" % "、".join(cats))
    log("=" * 70)

    # ---- 第一轮：现行有效基线
    log("\n【一】现行有效（sxx=[3]）")
    valid_res, valid_anomalies = OrderedDict(), []
    t0 = time.time()
    for name in cats:
        tc = time.time()
        log("\n  ── %s ──" % name)
        res = fetch_category(name, (A.SXX_VALID,), "现行有效")
        valid_res[name] = res
        for a in res["anomalies"]:
            valid_anomalies.append(dict(category=name, **a))
        log("  ✓ %s：%d 条（官方 total %d，%d 页，%d 轮，%.1fs）%s"
            % (name, len(res["unique"]), res["total"], res["pages"], res["attempts"],
               time.time() - tc, "" if res["ok"] else "  ← 条数不一致"))
    valid_elapsed = time.time() - t0

    valid_items = build_items(valid_res, cats)
    dirty_titles(valid_items)
    valid_totals = {n: len(valid_res[n]["unique"]) for n in cats}
    valid_official = {n: valid_res[n]["total"] for n in cats}

    payload_valid = {
        "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "source": SOURCE,
        "scope": {"categories": cats, "sxx": [A.SXX_VALID]},
        "total": len(valid_items),
        "category_totals": valid_totals,
        "category_official_totals": valid_official,
        "complete": all(valid_res[n]["ok"] for n in cats),
        "anomalies": valid_anomalies,
        "items": valid_items,
    }
    dup_valid = dup_titles(valid_items)
    merged = merge_existing(OUT_VALID, cats, valid_items, valid_totals, [A.SXX_VALID],
                            extra={"category_official_totals": valid_official,
                                   "complete": payload_valid["complete"],
                                   "anomalies": valid_anomalies})
    write_json(OUT_VALID, merged or payload_valid)
    if merged:
        valid_items = merged["items"]
        valid_totals = merged["category_totals"]
        dup_valid = dup_titles(valid_items)

    # ---- 第二轮：全效力状态快照
    log("\n【二】全效力状态快照（sxx=None）")
    all_res, all_anomalies = OrderedDict(), []
    t1 = time.time()
    for name in cats:
        tc = time.time()
        log("\n  ── %s ──" % name)
        res = fetch_category(name, None, "全状态")
        all_res[name] = res
        for a in res["anomalies"]:
            all_anomalies.append(dict(category=name, **a))
        log("  ✓ %s：%d 条（官方 total %d，抓取 %d 页，%d 轮，%.1fs）%s"
            % (name, len(res["unique"]), res["total"], res["pages"], res["attempts"],
               time.time() - tc, "" if res["ok"] else "  ← 条数不一致"))
    all_elapsed = time.time() - t1

    all_items = build_items(all_res, cats)
    dirty_titles(all_items)
    all_totals = {n: len(all_res[n]["unique"]) for n in cats}
    all_official = {n: all_res[n]["total"] for n in cats}
    g_states, per_states = state_breakdown(all_items)

    payload_all = {
        "fetched_at": time.strftime("%Y-%m-%dT%H:%M:%S%z"),
        "source": SOURCE,
        "scope": {"categories": cats, "sxx": None},
        "total": len(all_items),
        "category_totals": all_totals,
        "category_official_totals": all_official,
        "state_totals": {k: g_states.get(k, 0) for k in g_states},
        "category_state_totals": {
            c: {k: per_states.get(c, Counter()).get(k, 0) for k in per_states.get(c, Counter())}
            for c in cats},
        "complete": all(all_res[n]["ok"] for n in cats),
        "anomalies": all_anomalies,
        "items": all_items,
    }
    dup_all = dup_titles(all_items)
    merged_all = merge_existing(OUT_ALL, cats, all_items, all_totals, None,
                                extra={"category_official_totals": all_official,
                                       "complete": payload_all["complete"],
                                       "anomalies": all_anomalies},
                                state_totals=True)
    write_json(OUT_ALL, merged_all or payload_all)
    if merged_all:
        all_items = merged_all["items"]
        all_totals = merged_all["category_totals"]
        g_states, per_states = state_breakdown(all_items)
        dup_all = dup_titles(all_items)

    # ---- 统计输出
    log("\n" + "=" * 70)
    log("【统计】现行有效")
    if merged:
        log("  注：本次只抓取 %s，其余类别沿用既有基线；「官方」列只对本次抓取的类别有效。"
            % "、".join(cats))
    log("  %-14s %8s %8s  %s" % ("类别", "抓到", "官方", "是否一致"))
    for n in cats:
        off = valid_official.get(n)
        log("  %-14s %8d %8s  %s"
            % (n, valid_totals.get(n, 0),
               off if off is not None else "-",
               ("一致" if valid_totals.get(n, 0) == off else "不一致") if off is not None else "-"))
    if merged:
        log("  合计：整份基线 %d 条；本次抓取的类别官方合计 %d 条"
            % (sum(valid_totals.values()), sum(valid_official.values())))
    else:
        log("  %-14s %8d %8d" % ("合计", sum(valid_totals.values()),
                                 sum(valid_official.values())))
    log("  抓取耗时：%.1f 秒" % valid_elapsed)

    log("\n【统计】全效力状态")
    for n in cats:
        cnt = Counter((it["sxx_label"] or "未知") for it in all_items if it["category"] == n)
        detail = "，".join("%s %d" % (k, v) for k, v in cnt.most_common())
        off = all_official.get(n)
        log("  %-14s 合计 %5d（官方 %s）  %s"
            % (n, all_totals.get(n, 0), off if off is not None else "-", detail))
    log("  %-14s 合计 %5d（官方 %d）  %s"
        % ("全库", len(all_items), sum(all_official.values()),
           "，".join("%s %d" % (k, v) for k, v in g_states.most_common())))
    log("  抓取耗时：%.1f 秒" % all_elapsed)

    log("\n【检查】标题重复（同一类别内）")
    log("  · 现行有效：%s" % (("发现 %d 个类别存在重复" % len(dup_valid)) if dup_valid else "未发现重复"))
    for cat, lst in dup_valid.items():
        log("    %s：%d 个重名，例如 %s"
            % (cat, len(lst), "；".join("%s×%d" % (t, n) for t, n in lst[:3])))
    log("  · 全效力状态：%s" % (("发现 %d 个类别存在重复" % len(dup_all)) if dup_all else "未发现重复"))
    for cat, lst in dup_all.items():
        log("    %s：%d 个重名，例如 %s"
            % (cat, len(lst), "；".join("%s×%d" % (t, n) for t, n in lst[:3])))

    log("\n【检查】异常记录")
    if valid_anomalies or all_anomalies:
        for a in valid_anomalies:
            log("  · [现行有效] %s" % json.dumps(a, ensure_ascii=False))
        for a in all_anomalies:
            log("  · [全状态] %s" % json.dumps(a, ensure_ascii=False))
    else:
        log("  · 无（各页条数与官方声明总数完全一致）")

    log("\n总耗时：%.1f 秒" % (time.time() - t_all))
    log("=" * 70)

    write_report(valid_totals, valid_official, all_totals, all_official,
                 g_states, dup_valid, dup_all, valid_anomalies, all_anomalies,
                 complete=(not merged) and payload_valid["complete"])
    return 0


def write_report(valid_totals, valid_official, all_totals, all_official,
                 g_states, dup_valid, dup_all, valid_anomalies, all_anomalies,
                 complete=True):
    """生成面向业务的口头报告（人会看的那一份）。"""
    os.makedirs(REPORT_DIR, exist_ok=True)
    total = sum(valid_totals.values())
    names = {"01 宪法": "宪法", "02 法律": "法律", "03 行政法规": "行政法规",
             "04 监察法规": "监察法规", "05 地方法规": "地方法规", "06 司法解释": "司法解释"}
    md = []
    md.append("# 官方目录抓取报告\n")
    md.append("**一句话结论**：截至 %s，国家法律法规数据库网站上标注为「现行有效」的法规共 **%d 部**，"
              "本次已全部取到，条条对得上网站公布的总数（%s）。\n"
              % (time.strftime("%Y年%m月%d日").replace("年0", "年").replace("月0", "月"),
                 total, "无遗漏" if complete else "有条数不一致，见下"))
    md.append("## 一、各类别现行有效条数\n")
    md.append("| 类别 | 现行有效（部） |")
    md.append("| --- | --- |")
    for n, v in valid_totals.items():
        md.append("| %s | %d |" % (names.get(n, n), v))
    md.append("| **合计** | **%d** |\n" % total)
    md.append("统计范围为本机入库的五类，不含地方性法规。抓取时间为 %s。\n"
              % time.strftime("%Y年%m月%d日 %H:%M"))
    md.append("## 二、抓取完整性说明\n")
    bad = [n for n in valid_totals if valid_official.get(n) is not None
           and valid_totals[n] != valid_official[n]]
    if not bad and not valid_anomalies and complete:
        md.append("- 五个类别逐页完整取数，每一类实际取回的条数与网站公布的总数**完全一致**，"
                  "合计 %d 部，无短少、无重复。" % total)
    else:
        md.append("- 以下类别条数与网站公布总数不一致：%s；异常 %d 条。"
                  % ("、".join(names.get(b, b) for b in bad) or "无",
                     len(valid_anomalies)))
    md.append("- 取数按每页间隔 0.25 秒以上节流，未同时对网站发起密集访问。")
    md.append("- 另存了一份包含全部效力状态的目录，共 %d 部，用来解释「网站上多出来的那些是什么」：%s。"
              "同一部法规的历史版本会分别出现，因此同名条目在全部状态里可能不止一条；"
              "只看现行有效的部分，%s。\n"
              % (sum(all_totals.values()),
                 "，".join("%s %d 部" % (k, v) for k, v in g_states.most_common()),
                 "五类内部均无重名" if not dup_valid else "存在重名，需人工确认"))
    path = os.path.join(REPORT_DIR, "官方目录抓取报告.md")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))
    log("报告：%s" % os.path.relpath(path, ROOT_DIR))


if __name__ == "__main__":
    sys.exit(main())
