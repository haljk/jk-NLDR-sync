# -*- coding: utf-8 -*-
"""常态化同步执行器：把本机库对齐到官方「现行有效」状态。

一次运行做四件事：
  1. 重新抓官方现行有效目录（唯一数据源）
  2. 重新盘点本机库
  3. 核对出差异（一致 / 待补抓 / 待移出 / 待复核）
  4. 按差异执行：补抓缺失的、把已非现行有效的移进归档目录，并留下变更记录

安全约束：
  * 默认只演练（dry-run），加 --apply 才真正动文件
  * 不删除任何文件，"移出"= 搬到 归档/非现行有效/<年月>/ 下，可复原
  * "待复核"（同名不同版本、身份不明）一律不自动处理，只列给人看

用法：
  python sync/daily_sync.py                 # 演练，看会动哪些文件
  python sync/daily_sync.py --apply         # 真正执行
  python sync/daily_sync.py --apply --skip-fetch   # 沿用已有官方快照（离线复盘用）
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import flk_api as A                                     # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
REPORT_DIR = os.path.join(DATA, "reports")
LOG_DIR = os.path.join(DATA, "logs")
LIBRARY = A.library_root()
ARCHIVE = os.path.join(ROOT, "归档", "非现行有效")
RECONCILE = os.path.join(DATA, "reconcile_result.json")

ILLEGAL = re.compile(r'[\\/:*?"<>|\r\n\t]')

# 中文 Windows 终端默认 GBK：子进程若按 GBK 输出、父进程按 UTF-8 解码，会把无法表示的
# 字符带进日志，print 时抛 UnicodeEncodeError 直接中断同步（实测会在建索引那一步崩）。
# 统一口径：子进程强制 UTF-8 输出；父进程输出遇不可编码字符只替换、不抛错。
try:
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass


def log(msg):
    print("[%s] %s" % (time.strftime("%H:%M:%S"), msg), flush=True)


def ensure_category_dirs():
    """保证六个类别目录都在（含按口径必须留空的 05 地方法规）。

    新克隆一份代码、或库目录被清空时，靠这一步把结构先立起来，后续脚本才有地方落文件。
    """
    os.makedirs(LIBRARY, exist_ok=True)
    for name in A.CATEGORIES:
        os.makedirs(os.path.join(LIBRARY, name), exist_ok=True)


def safe_name(title):
    """官方标题 -> 可用文件名（去掉 Windows 不允许的字符）。"""
    s = ILLEGAL.sub("", str(title or "")).strip()
    s = s.rstrip(". ")
    return s[:180]


def run_step(script, extra=None, brief=False):
    cmd = [sys.executable, os.path.join(HERE, script)] + (extra or [])
    log("执行 %s" % script)
    env = dict(os.environ)
    env.setdefault("PYTHONIOENCODING", "utf-8")   # 子脚本一律 UTF-8 输出，父进程按 UTF-8 解码
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    if p.stdout:
        lines = [x for x in p.stdout.strip().splitlines() if x.strip()]
        if brief and len(lines) > 12:
            lines = lines[:3] + ["   ……（共 %d 行，完整输出见 data/logs）" % len(lines)] + lines[-6:]
        for line in lines:
            log("   " + line)
    if p.returncode != 0:
        raise SystemExit("%s 失败：%s" % (script, (p.stderr or "")[-800:]))


def fetch_missing(items, apply_changes, changes, delay=0.15):
    """补抓本机缺失的法规。官方 Word 原样落盘，文件名 = 法规标题。"""
    os.makedirs(LIBRARY, exist_ok=True)
    added = 0
    for i, it in enumerate(items, 1):
        cat = it.get("category") or ""
        title = it.get("title") or ""
        fn = safe_name(title) + ".docx"
        cat_dir = os.path.join(LIBRARY, cat)
        dst = os.path.join(cat_dir, fn)
        if os.path.exists(dst):
            changes.append({"action": "跳过", "reason": "目标文件已存在", "category": cat,
                            "title": title, "path": os.path.relpath(dst, ROOT)})
            continue
        if not apply_changes:
            changes.append({"action": "待新增", "category": cat, "title": title,
                            "official_bbbs": it.get("official_bbbs"),
                            "path": os.path.relpath(dst, ROOT)})
            continue
        try:
            blob = A.download_docx(it["official_bbbs"])
            if blob[:2] != b"PK":
                raise RuntimeError("不是 docx")
            os.makedirs(cat_dir, exist_ok=True)
            with open(dst, "wb") as fh:
                fh.write(blob)
            added += 1
            changes.append({"action": "新增", "category": cat, "title": title,
                            "official_bbbs": it.get("official_bbbs"),
                            "official_gbrq": it.get("official_gbrq"),
                            "path": os.path.relpath(dst, ROOT), "bytes": len(blob)})
            log("   新增 %s / %s" % (cat, fn))
        except Exception as e:
            changes.append({"action": "新增失败", "category": cat, "title": title,
                            "reason": str(e)[:200], "path": os.path.relpath(dst, ROOT)})
            log("   失败 %s：%s" % (fn, str(e)[:100]))
        if i % 10 == 0:
            log("   补抓进度 %d/%d" % (i, len(items)))
        time.sleep(delay)
    return added


def archive_obsolete(items, apply_changes, changes):
    """把已非现行有效的文件搬进归档目录（不删除）。"""
    stamp = time.strftime("%Y%m")
    moved = 0
    for it in items:
        rel = it.get("rel_path") or ""
        src = os.path.join(ROOT, rel)
        if not os.path.exists(src):
            continue
        dst = os.path.join(ARCHIVE, stamp, rel)
        if not apply_changes:
            changes.append({"action": "待移出", "category": it.get("category"),
                            "title": it.get("title"), "reason": it.get("reason"),
                            "from": rel, "to": os.path.relpath(dst, ROOT)})
            continue
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        shutil.move(src, dst)
        moved += 1
        changes.append({"action": "移出", "category": it.get("category"),
                        "title": it.get("title"), "reason": it.get("reason"),
                        "from": rel, "to": os.path.relpath(dst, ROOT)})
        log("   移出 %s -> %s" % (rel, os.path.relpath(dst, ROOT)))
    return moved


def write_record(changes, apply_changes, stats, pending):
    os.makedirs(LOG_DIR, exist_ok=True)
    ts = time.strftime("%Y%m%d_%H%M%S")
    rec = {"run_at": time.strftime("%Y-%m-%d %H:%M:%S"), "applied": bool(apply_changes),
           "stats": stats, "changes": changes, "need_review": pending}
    path = os.path.join(LOG_DIR, "sync_%s.json" % ts)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(rec, fh, ensure_ascii=False, indent=1)
    hist = os.path.join(DATA, "sync_history.json")
    rows = []
    if os.path.exists(hist):
        try:
            with open(hist, "r", encoding="utf-8") as fh:
                rows = json.load(fh)
        except Exception:
            rows = []
    rows.append({"run_at": rec["run_at"], "applied": rec["applied"],
                 "stats": stats, "log": os.path.relpath(path, ROOT).replace("\\", "/")})
    with open(hist, "w", encoding="utf-8") as fh:
        json.dump(rows[-200:], fh, ensure_ascii=False, indent=1)
    return path


def collect_today_changes():
    """把当天所有运行记录里的变更合并起来。

    同一天可能因为重试、手工补跑而执行多次；报告要体现「今天一共动了什么」，
    不能被最后一次「无变化」的补跑覆盖掉。
    """
    prefix = "sync_%s_" % time.strftime("%Y%m%d")
    merged, runs = [], 0
    if not os.path.isdir(LOG_DIR):
        return merged, runs
    for name in sorted(os.listdir(LOG_DIR)):
        if not (name.startswith(prefix) and name.endswith(".json")):
            continue
        try:
            with open(os.path.join(LOG_DIR, name), "r", encoding="utf-8") as fh:
                rec = json.load(fh)
        except Exception:
            continue
        runs += 1
        if not rec.get("applied"):
            continue
        for c in rec.get("changes") or []:
            key = (c.get("action"), c.get("title"), c.get("path") or c.get("from"))
            if key not in [(x.get("action"), x.get("title"), x.get("path") or x.get("from")) for x in merged]:
                merged.append(c)
    return merged, runs


def write_report(apply_changes, stats, changes, pending):
    os.makedirs(REPORT_DIR, exist_ok=True)
    day_changes, day_runs = collect_today_changes()
    md = ["# 同步执行记录（%s）\n" % time.strftime("%Y-%m-%d %H:%M"),
          "本次为**%s**。\n" % ("实际执行" if apply_changes else "演练（未改动任何文件）")]
    md.append("## 本次结果\n")
    md.append("- 官方现行有效：%d 部" % stats["official_valid"])
    md.append("- 本机文件：%d 个" % stats["local_files"])
    md.append("- 已对齐：%d" % stats["aligned"])
    md.append("- 新增入库：%d" % stats["added"])
    md.append("- 移出归档：%d" % stats["moved"])
    md.append("- 待人工复核：%d" % stats["pending"])
    idx = os.path.join(DATA, "法规库全量索引.csv")
    if os.path.exists(idx):
        try:
            with open(idx, "r", encoding="utf-8-sig") as fh:
                n_rows = max(0, sum(1 for _ in fh) - 1)
            md.append("- 全量索引表：%d 行（data/法规库全量索引.csv，已同步刷新）" % n_rows)
        except Exception:
            pass
    md.append("")
    if day_runs > 1:
        n_add = sum(1 for c in day_changes if c.get("action") == "新增")
        n_move = sum(1 for c in day_changes if c.get("action") == "移出")
        md.append("> 今天共执行 %d 次（含重试/补跑）；当日累计新增 %d 部、移出归档 %d 部，明细见下。\n"
                  % (day_runs, n_add, n_move))
    show = day_changes if day_changes else changes
    if show:
        md.append("## 变更明细%s\n" % ("（当日累计）" if day_runs > 1 else ""))
        for c in show[:200]:
            extra = ""
            if c.get("reason"):
                extra = "（%s）" % c["reason"]
            md.append("- %s｜%s｜%s%s" % (c.get("action"), c.get("category"), c.get("title"), extra))
        if len(show) > 200:
            md.append("- ……其余 %d 条见 data/logs 下的运行记录" % (len(show) - 200))
        md.append("")
    if pending:
        md.append("## 待人工复核（不会自动处理）\n")
        for p in pending[:80]:
            md.append("- %s｜%s｜%s" % (p.get("category"), p.get("title"), p.get("reason") or ""))
        md.append("")
    path = os.path.join(REPORT_DIR, "同步记录_%s.md" % time.strftime("%Y%m%d"))
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(md))
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true", help="真正改动文件（默认只演练）")
    ap.add_argument("--skip-fetch", action="store_true", help="跳过官网抓取，用现有快照")
    ap.add_argument("--skip-scan", action="store_true", help="跳过本机盘点，用现有快照")
    ap.add_argument("--skip-index", action="store_true", help="跳过全量索引表重建")
    a = ap.parse_args()

    log("=" * 56)
    log("法律法规库同步开始（%s）" % ("执行" if a.apply else "演练"))
    ensure_category_dirs()
    if not a.skip_fetch:
        run_step("fetch_official.py", brief=True)
    if not a.skip_scan:
        run_step("scan_library.py", brief=True)
    run_step("reconcile.py")

    with open(RECONCILE, "r", encoding="utf-8") as fh:
        rec = json.load(fh)
    miss = rec["details"].get("本机缺失", [])
    gone = rec["details"].get("应予移出", [])
    review = rec["details"].get("待复核", []) + rec["details"].get("身份不明", [])

    changes = []
    added = fetch_missing(miss, a.apply, changes)
    moved = archive_obsolete(gone, a.apply, changes)

    stats = {"official_valid": rec.get("official_valid", 0),
             "local_files": rec.get("local_files", 0),
             "aligned": rec.get("los", {}).get("一致", 0),
             "added": added, "moved": moved, "pending": len(review)}

    # 真的动过文件，就重新盘点+核对一次，让报告和索引表反映「同步之后」的状态，
    # 而不是「同步之前发现的差异」——否则索引表会挂着已归档的旧文件名。
    if a.apply and (added or moved):
        log("已改动文件，重新盘点与核对，刷新为同步后的状态")
        run_step("scan_library.py", brief=True)
        run_step("reconcile.py")
        with open(RECONCILE, "r", encoding="utf-8") as fh:
            rec2 = json.load(fh)
        stats["local_files"] = rec2.get("local_files", stats["local_files"])
        stats["aligned"] = rec2.get("los", {}).get("一致", stats["aligned"])
        stats["official_valid"] = rec2.get("official_valid", stats["official_valid"])

    # 索引表最后建，保证和磁盘最终状态一致
    if not a.skip_index:
        run_step("build_index_csv.py", brief=True)

    logpath = write_record(changes, a.apply, stats, review)
    rpt = write_report(a.apply, stats, changes, review)

    log("-" * 56)
    log("官方现行有效 %d 部｜本机 %d 个｜已对齐 %d" % (stats["official_valid"], stats["local_files"], stats["aligned"]))
    log("本次：新增 %d，移出 %d，待人工复核 %d%s"
        % (added or sum(1 for c in changes if c["action"] == "待新增"),
           moved or sum(1 for c in changes if c["action"] == "待移出"),
           len(review), "" if a.apply else "（演练，未改动文件）"))
    log("记录：%s" % os.path.relpath(logpath, ROOT))
    log("报告：%s" % os.path.relpath(rpt, ROOT))
    log("同步结束")


if __name__ == "__main__":
    main()
