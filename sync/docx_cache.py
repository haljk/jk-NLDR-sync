# -*- coding: utf-8 -*-
"""官方 Word 原件缓存：把「现行有效」的官方 Word 原样文件抓到本地留底。

用途：
  1. 内容保真核对——拿官方原样文件和本机文件逐条比，才知道本机有没有缺条文；
  2. 重建某个文件时，直接从缓存取，不必再访问官网。

落盘：data/cache/official/<bbbs>.docx   （新版 Word）
      data/cache/official/<bbbs>.doc    （Word 97-2003，官方约 49 部的原件仍是旧格式）
      data/cache/converted/<bbbs>.docx  （旧格式经本机 Word 转换后的结果）

.cache 可按 bbbs 断点续跑，重复运行不会重复下载。
"""
import argparse
import json
import os
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import flk_api as A                                     # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(ROOT, "data")
CACHE = os.path.join(DATA, "cache", "official")
CONVERTED = os.path.join(DATA, "cache", "converted")
CATALOG = os.path.join(DATA, "official_catalog.json")

BATCH = 10          # 官方批量下载接口单次上限约 10 份
OLE_MAGIC = b"\xd0\xcf\x11\xe0"


def load_todo():
    with open(CATALOG, "r", encoding="utf-8") as fh:
        cat = json.load(fh)
    return [it for it in cat.get("items", []) if it.get("bbbs")]


def find_cached(bbbs):
    """返回缓存里的官方原件路径（.docx 或 .doc），没有则 None。"""
    for ext in (".docx", ".doc"):
        p = os.path.join(CACHE, bbbs + ext)
        if os.path.exists(p) and os.path.getsize(p) > 2000:
            return p
    return None


def readable_docx(bbbs):
    """返回可用 python-docx 读取的路径：优先转换件，其次原生 .docx。"""
    p = os.path.join(CONVERTED, bbbs + ".docx")
    if os.path.exists(p) and os.path.getsize(p) > 2000:
        return p
    p = os.path.join(CACHE, bbbs + ".docx")
    if os.path.exists(p) and os.path.getsize(p) > 2000:
        return p
    return None


def save_blob(bbbs, blob):
    ext = ".docx" if blob[:2] == b"PK" else (".doc" if blob[:4] == OLE_MAGIC else ".bin")
    with open(os.path.join(CACHE, bbbs + ext), "wb") as fh:
        fh.write(blob)
    return ext


def cmd_stat(a):
    todo = load_todo()
    docx = sum(1 for it in todo if os.path.exists(os.path.join(CACHE, it["bbbs"] + ".docx")))
    doc = sum(1 for it in todo if os.path.exists(os.path.join(CACHE, it["bbbs"] + ".doc")))
    conv = sum(1 for it in todo if os.path.exists(os.path.join(CONVERTED, it["bbbs"] + ".docx")))
    print("现行有效基线 %d 部｜新版 Word %d｜旧版 .doc %d｜已转换 %d｜待补 %d"
          % (len(todo), docx, doc, conv, len(todo) - docx - doc))


def cmd_sync(a):
    os.makedirs(CACHE, exist_ok=True)
    todo = [it for it in load_todo() if not find_cached(it["bbbs"])]
    if a.total:
        todo = todo[:a.total]
    if not todo:
        print("缓存已齐，无需下载")
        return
    print("待下载 %d 部，分批 %d 份/次" % (len(todo), BATCH))
    ok = fail = 0
    legacy = []
    t0 = time.time()
    for start in range(0, len(todo), BATCH):
        chunk = todo[start:start + BATCH]
        ids = [x["bbbs"] for x in chunk]
        try:
            pairs = A.download_urls_batch(ids)
        except Exception as e:
            fail += len(ids)
            print("  取链接失败 %d 份：%s" % (len(ids), str(e)[:120]))
            time.sleep(3)
            continue
        for bbbs, url in pairs:
            if not url:
                fail += 1
                continue
            try:
                blob = A.fetch_bytes(url)
                if blob[:2] != b"PK" and blob[:4] != OLE_MAGIC:
                    raise RuntimeError("既不是 docx 也不是 doc")
                ext = save_blob(bbbs, blob)
                if ext == ".doc":
                    legacy.append(bbbs)
                ok += 1
            except Exception as e:
                fail += 1
                print("  下载失败 %s：%s" % (bbbs, str(e)[:90]))
        done = min(start + BATCH, len(todo))
        if done % 200 < BATCH:
            print("  进度 %d/%d（成功 %d 失败 %d，已用 %.1f 分钟）"
                  % (done, len(todo), ok, fail, (time.time() - t0) / 60))
    print("完成：成功 %d（其中旧版 .doc %d），失败 %d，用时 %.1f 分钟"
          % (ok, len(legacy), fail, (time.time() - t0) / 60))


def cmd_convert(a):
    """把缓存里的旧版 .doc 用本机 Word 转成 .docx。"""
    os.makedirs(CONVERTED, exist_ok=True)
    todo = [it["bbbs"] for it in load_todo()
            if os.path.exists(os.path.join(CACHE, it["bbbs"] + ".doc"))
            and not os.path.exists(os.path.join(CONVERTED, it["bbbs"] + ".docx"))]
    if a.total:
        todo = todo[:a.total]
    if not todo:
        print("没有需要转换的旧版 .doc")
        return
    listfile = os.path.join(DATA, "cache", "convert_list.txt")
    os.makedirs(os.path.dirname(listfile), exist_ok=True)
    with open(listfile, "w", encoding="utf-8") as fh:
        for b in todo:
            fh.write("%s|%s\n" % (os.path.join(CACHE, b + ".doc"),
                                  os.path.join(CONVERTED, b + ".docx")))
    print("待转换 %d 部，开始调用本机 Word…" % len(todo))
    p = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
                        "-File", os.path.join(HERE, "convert_doc.ps1"),
                        "-ListFile", listfile],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    for line in (p.stdout or "").strip().splitlines()[-30:]:
        print("  " + line)
    if p.returncode != 0:
        print("转换进程异常：", (p.stderr or "")[-400:])


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("sync"); p.add_argument("--total", type=int, default=0); p.set_defaults(fn=cmd_sync)
    p = sub.add_parser("convert"); p.add_argument("--total", type=int, default=0); p.set_defaults(fn=cmd_convert)
    p = sub.add_parser("stat"); p.set_defaults(fn=cmd_stat)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
