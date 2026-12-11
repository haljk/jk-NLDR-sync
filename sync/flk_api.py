# -*- coding: utf-8 -*-
"""国家法律法规数据库（flk.npc.gov.cn）官方接口封装。

唯一数据源：https://flk.npc.gov.cn/index
本模块只做「取数」，不做业务判定；判定逻辑放在 reconcile.py / daily_sync.py。

已实测确认的接口（2026-11-28 探测）：
  POST /law-search/search/list          检索列表（分页）
  GET  /law-search/search/enumData      分类枚举（category code 树）
  GET  /law-search/search/flfgDetails   单篇详情（含 ossFile 路径）
  GET  /law-search/download/pc          取下载直链 {format, bbbs, fileId}
  GET  /law-search/index/aggregateData  首页聚合（各类别总数）

接口无需登录、无需 Cookie，但官方站点前面挂了一层 WAF（WZWS）。实测结论：
  * Python urllib 的 GET 会被 WAF 判为机器人，返回 JS 挑战页 -> 不可用
  * curl.exe（Windows 自带）正常通过
  * 但只要带上 `--compressed`（即 Accept-Encoding）或 Accept-Language，就会触发挑战
因此本模块统一用 curl.exe 作为传输层，且**不发压缩协商、不发 Accept-Language**。
改动这两条会立刻导致全站被挑战，勿动。
"""
import json
import os
import random
import shutil
import subprocess
import tempfile
import time
import urllib.parse

BASE = "https://flk.npc.gov.cn"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36")

CURL = shutil.which("curl.exe") or shutil.which("curl") or "curl.exe"

# ---------------------------------------------------------------- 口径常量
# 效力状态：官方 sxx 字段
SXX_VALID = 3        # 现行有效
SXX_REPEALED = 1     # 已废止
SXX_AMENDED = 2      # 已修改
SXX_PENDING = 4      # 尚未生效
SXX_LABEL = {1: "已废止", 2: "已修改", 3: "现行有效", 4: "尚未生效"}

# 一级类别 -> 分类码（来自 /law-search/search/enumData 的 flfgfl 树）
CATEGORIES = {
    "01 宪法": [100],
    "02 法律": [101, 102, 110, 120, 130, 140, 150, 155, 160, 170, 180, 190, 195, 200],
    "03 行政法规": [201, 210, 215],
    "04 监察法规": [220],
    "05 地方法规": [221, 222, 230, 260, 270, 290, 295, 300, 305, 310],
    "06 司法解释": [311, 320, 330, 340, 350],
}

# 本机纳入同步范围的类别（地方法规暂时不取，目录置空）
SYNC_CATEGORIES = ["01 宪法", "02 法律", "03 行政法规", "04 监察法规", "06 司法解释"]

# 本机库目录名（保持现状命名，勿改）
LIBRARY_ROOT_NAME = "国家法律法规数据库"

PAGE_SIZE = 100
TIMEOUT = 40


class FlkError(RuntimeError):
    pass


class FlkChallenge(FlkError):
    """拿到的是 WAF 的 JS 挑战页，而不是真实 JSON。"""


# WAF 放行机制（已实测，勿改）：首次请求返回 307 + Set-Cookie: wzws_cid，
# 浏览器会自动重发；curl 必须带 cookie jar 并在重定向后重发原请求，才能拿到真数据。
# 没有 -c/-b 会变成重定向死循环，没有 --post301/302/303 会让 POST 变成 GET 而丢参数。
COOKIE_JAR = os.path.join(tempfile.gettempdir(), "flk_wzws_cookies.txt")

MIN_INTERVAL = float(os.environ.get("FLK_MIN_INTERVAL", "0.12"))
CHALLENGE_PAUSE = float(os.environ.get("FLK_CHALLENGE_PAUSE", "8"))
CHALLENGE_RETRIES = 5
_last_call = [0.0]


def _throttle():
    gap = time.time() - _last_call[0]
    if gap < MIN_INTERVAL:
        time.sleep(MIN_INTERVAL - gap)
    _last_call[0] = time.time()


def _curl(args, want_json=True):
    """用 curl 发一次请求，返回 (http_code, body_bytes)。

    注意：不要加 --compressed / Accept-Language，会触发 WAF 挑战（已实测）。
    """
    _throttle()
    fd, path = tempfile.mkstemp(prefix="flk_", suffix=".bin")
    os.close(fd)
    try:
        cmd = [CURL, "-sS", "-L", "--max-redirs", "6", "--post301", "--post302", "--post303",
               "-c", COOKIE_JAR, "-b", COOKIE_JAR,
               "-o", path, "-w", "%{http_code}",
               "-A", UA,
               "-H", "Accept: application/json, text/plain, */*",
               "-H", "Referer: " + BASE + "/search"] + args
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=TIMEOUT + 60)
        if p.returncode != 0:
            raise FlkError("curl 失败 rc=%s :: %s" % (p.returncode, (p.stderr or "").strip()[:200]))
        code = (p.stdout or "").strip()
        with open(path, "rb") as fh:
            body = fh.read()
        if want_json and body[:1] != b"{":
            raise FlkChallenge("命中 WAF 挑战页（http %s，%d 字节）" % (code, len(body)))
        return code, body
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def _request(url, data=None, headers=None, timeout=TIMEOUT, retries=4):
    """统一请求入口：data 为 bytes 时走 POST，否则 GET。

    被 WAF 挑战时按 CHALLENGE_PAUSE 静置后重试；重试仍不行才抛错。
    """
    tmp_body = None
    last = None
    attempt = 0
    ch_used = 0
    net_used = 0
    while attempt < retries:
        attempt += 1
        try:
            args = []
            if data is not None:
                fd, tmp_body = tempfile.mkstemp(prefix="flkbody_", suffix=".json")
                with os.fdopen(fd, "wb") as fh:
                    fh.write(data)
                args += ["-X", "POST", "-H", "Content-Type: application/json;charset=UTF-8",
                         "--data-binary", "@" + tmp_body]
            for k, v in (headers or {}).items():
                if k.lower() in ("user-agent", "accept", "referer", "cookie", "content-type"):
                    continue
                args += ["-H", "%s: %s" % (k, v)]
            _, body = _curl(args + [url])
            return body
        except FlkChallenge as e:
            last = e
            ch_used += 1
            if ch_used >= CHALLENGE_RETRIES:
                raise
            time.sleep(CHALLENGE_PAUSE + 6 * ch_used)     # 静置后重试
        except Exception as e:
            last = e
            net_used += 1
            time.sleep(2 ** net_used + random.random())
        finally:
            if tmp_body and os.path.exists(tmp_body):
                try:
                    os.unlink(tmp_body)
                except OSError:
                    pass
                tmp_body = None
    raise FlkError("请求失败 %s :: %s" % (url, last))


def _json(url, data=None, headers=None, timeout=TIMEOUT, retries=4):
    raw = _request(url, data=data, headers=headers, timeout=timeout, retries=retries)
    try:
        return json.loads(raw.decode("utf-8"))
    except Exception:
        raise FlkError("返回不是 JSON：%s" % raw[:200])


# ---------------------------------------------------------------- 接口封装
def enum_data():
    """分类枚举：{'flfgfl': {...树...}, 'zdjgfl': {...}}"""
    return _json(BASE + "/law-search/search/enumData?")["data"]


def aggregate():
    """首页聚合：各类别总条数（含全部效力状态）。"""
    return _json(BASE + "/law-search/index/aggregateData")["data"]


def search_page(code_ids, sxx=(SXX_VALID,), page=1, size=PAGE_SIZE,
                search_content="", search_range=1, search_type=2,
                order="-1", sort="sxrq"):
    """单页检索。

    code_ids    : 分类码列表（CATEGORIES 的值）
    sxx         : 效力状态过滤，默认只要现行有效；传 None 表示不过滤
    order/sort  : 官方排序参数。order 必须是 "-1"（降序），传 "asc" 等非数字会 500
    """
    body = {
        "searchRange": search_range,
        "sxrq": [],
        "gbrq": [],
        "searchType": search_type,
        "sxx": [] if sxx is None else list(sxx),
        "gbrqYear": [],
        "flfgCodeId": list(code_ids),
        "zdjgCodeId": [],
        "searchContent": search_content,
        "orderByParam": {"order": order, "sort": sort},
        "pageNum": page,
        "pageSize": size,
    }
    payload = json.dumps(body, ensure_ascii=False).encode("utf-8")
    j = _json(BASE + "/law-search/search/list", data=payload)
    if j.get("code") != 200:
        raise FlkError("检索失败：%s" % json.dumps(j, ensure_ascii=False)[:200])
    return j


def search_all(code_ids, sxx=(SXX_VALID,), size=PAGE_SIZE, delay=0.25,
               max_pages=None, log=None):
    """按分类码全量翻页取回，返回 (total, rows)。"""
    rows, page, total = [], 1, None
    while True:
        j = search_page(code_ids, sxx=sxx, page=page, size=size)
        if total is None:
            total = int(j.get("total") or 0)
            if log:
                log("  共 %d 条，分 %d 页（每页 %d）" % (total, (total + size - 1) // size, size))
        batch = j.get("rows") or []
        if not batch:
            break
        rows.extend(batch)
        if len(rows) >= total:
            break
        if max_pages and page >= max_pages:
            break
        page += 1
        time.sleep(delay)
    return total or 0, rows


def detail(bbbs, file_id=""):
    """单篇详情。返回 data 段（含 ossFile / 相关文件 / 效力状态）。"""
    q = {"bbbs": bbbs}
    if file_id:
        q["fileId"] = file_id
    j = _json(BASE + "/law-search/search/flfgDetails?" + urllib.parse.urlencode(q))
    if j.get("code") != 200:
        raise FlkError("详情失败 %s：%s" % (bbbs, json.dumps(j, ensure_ascii=False)[:200]))
    return j["data"]


def download_url(bbbs, fmt="docx", file_id=""):
    """取下载直链（官方返回的 OSS 预签名地址，约 1 小时有效）。"""
    q = {"format": fmt, "bbbs": bbbs, "fileId": file_id}
    j = _json(BASE + "/law-search/download/pc?" + urllib.parse.urlencode(q))
    if j.get("code") != 200:
        raise FlkError("取下载链接失败 %s：%s" % (bbbs, json.dumps(j, ensure_ascii=False)[:200]))
    data = j.get("data") or {}
    return data.get("url") or data.get("urlIn")


def fetch_bytes(url, timeout=90, retries=3):
    """下载二进制（docx/pdf）。直链在对象存储上，不走 WAF，但仍用 curl 保持统一。"""
    last = None
    for attempt in range(retries):
        try:
            fd, path = tempfile.mkstemp(prefix="flkdl_", suffix=".bin")
            os.close(fd)
            try:
                p = subprocess.run(
                    [CURL, "-sS", "-o", path, "-w", "%{http_code}", "-A", UA, url],
                    capture_output=True, text=True, timeout=timeout + 60)
                code = (p.stdout or "").strip()
                if p.returncode != 0 or not code.startswith("2"):
                    raise FlkError("HTTP %s" % code)
                with open(path, "rb") as fh:
                    return fh.read()
            finally:
                try:
                    os.unlink(path)
                except OSError:
                    pass
        except Exception as e:
            last = e
            time.sleep(2 ** attempt + random.random())
    raise FlkError("下载失败 %s :: %s" % (url[:80], last))


def download_docx(bbbs, file_id=""):
    """按 bbbs 直接取官方 Word 原件，返回 bytes。"""
    return fetch_bytes(download_url(bbbs, "docx", file_id))


def download_urls_batch(bbbs_list, fmt="docx"):
    """批量取下载直链（一次请求拿多份，官方单次上限约 10 份）。

    返回 [(bbbs, url)]，顺序与入参一致；缺失的 url 为 None。
    """
    payload = json.dumps([{"bbbs": b, "format": fmt} for b in bbbs_list],
                         ensure_ascii=False).encode("utf-8")
    j = _json(BASE + "/law-search/download/batch", data=payload)
    if j.get("code") != 200:
        raise FlkError("批量取链接失败：%s" % json.dumps(j, ensure_ascii=False)[:200])
    urls = [(it.get("url") or it.get("urlIn")) for it in (j.get("data") or [])]
    return list(zip(bbbs_list, urls))


def category_of(code_id):
    """分类码 -> 本机目录名。"""
    for name, codes in CATEGORIES.items():
        if code_id in codes:
            return name
    return ""


def strip_highlight(title):
    """去掉标题里的检索高亮标记（searchContent 非空时官方会插 <em> 标签）。"""
    if not title:
        return ""
    import re
    return re.sub(r"<[^>]+>", "", str(title)).strip()


def library_root():
    """本机库根目录（项目目录/国家法律法规数据库）。"""
    here = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(os.path.dirname(here), LIBRARY_ROOT_NAME)


def project_root():
    here = os.path.dirname(os.path.abspath(__file__))
    return os.path.dirname(here)


if __name__ == "__main__":
    # 冒烟自检：只取首页拿总数，不翻页
    print("官方一级类别 现行有效条数：")
    for name in SYNC_CATEGORIES:
        j = search_page(CATEGORIES[name], sxx=(SXX_VALID,), page=1, size=1)
        print("  %-12s %s" % (name, j.get("total")))
