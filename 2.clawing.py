# runner.py
# -*- coding: utf-8 -*-
from pathlib import Path

import asyncio
import json
import os
import re
import ssl
import hashlib
from datetime import datetime, timezone, timedelta
from urllib.parse import urlparse, parse_qs, unquote

import pandas as pd
import httpx
import trafilatura
from playwright.sync_api import sync_playwright


# =========================
# 配置（来自第一个脚本）
# =========================
BASE_DIR = Path(__file__).resolve().parent
INDEX0 = BASE_DIR / "Email_Index0.xlsx"
INDEX1 = BASE_DIR / "Email_Index1.xlsx"

INPUT_XLSX = BASE_DIR / "links.xlsx"
SHEET_NAME = "links_exploded"

COL_SUBJECT = "email_subject"
COL_TIME = "email_time"
COL_URL = "link"

OUT_DIR = BASE_DIR / "output"
OUT_OK = OUT_DIR / "articles.ndjson"
OUT_FAIL = OUT_DIR / "failures.ndjson"

MAX_CONCURRENCY = 6
TIMEOUT_S = 25
RETRY_HTTP = 2
MIN_TEXT_LEN = 200
BATCH_SIZE = 40

SAVE_HTML_CACHE = False
HTML_CACHE_DIR = BASE_DIR / "output" / "html_cache"

# ===================== 浏览器配置 =====================
# 优先尝试系统安装的 Edge，失败时自动回退到 Playwright 管理的 Chromium
# 如需切换浏览器，设置环境变量即可，无需改代码：
#   Windows: set BROWSER_CHANNEL=chrome
#   Mac/Linux: export BROWSER_CHANNEL=chrome
# 可选值："msedge" | "chrome" | "" （空字符串 = 直接用 Playwright 自带 Chromium）
BROWSER_CHANNEL = os.environ.get("BROWSER_CHANNEL", "msedge")

CN_TZ = timezone(timedelta(hours=8))

DEFAULT_HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/123.0.0.0 Safari/537.36"),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}

_write_lock = asyncio.Lock()


# =========================
# 工具函数
# =========================
def now_iso() -> str:
    return datetime.now(CN_TZ).isoformat(timespec="seconds")


def norm_url(u: str) -> str:
    if u is None:
        return ""
    u = str(u).strip().strip('"').strip("'")
    u = u.replace("_x000D_", "")
    u = u.replace("%0D", "").replace("%0d", "")
    u = u.replace("\r", "").replace("\n", "").replace("\t", "")
    u = re.sub(r"\s+", "", u)
    u = u.strip().strip(").,;]}>\")'")

    if not u:
        return ""
    if not re.match(r"^https?://", u, re.I):
        u = "https://" + u
    return u


def domain(url: str) -> str:
    try:
        return urlparse(url).netloc.lower()
    except Exception:
        return ""


def sha_id(s: str) -> str:
    return hashlib.sha256(s.encode("utf-8")).hexdigest()[:16]


async def write_ndjson(path: str, obj: dict):
    os.makedirs(Path(path).parent, exist_ok=True)
    line = json.dumps(obj, ensure_ascii=False) + "\n"
    async with _write_lock:
        with open(path, "a", encoding="utf-8") as f:
            f.write(line)


def cache_html(doc_id: str, html: str, suffix: str = ""):
    if not SAVE_HTML_CACHE:
        return
    os.makedirs(HTML_CACHE_DIR, exist_ok=True)
    p = HTML_CACHE_DIR / f"{doc_id}{suffix}.html"
    with p.open("w", encoding="utf-8") as f:
        f.write(html)


def normalize_email_time(x) -> str:
    if pd.isna(x):
        return ""
    try:
        ts = pd.to_datetime(x)
        if ts.tzinfo is None:
            dt = ts.to_pydatetime().replace(tzinfo=CN_TZ)
        else:
            dt = ts.to_pydatetime()
        return dt.isoformat(timespec="seconds")
    except Exception:
        return str(x)


def trafi_extract(html: str, url: str) -> dict | None:
    try:
        s = trafilatura.extract(
            html,
            url=url,
            output_format="json",
            with_metadata=True,
            include_links=True,
            include_images=True,
            include_comments=False
        )
        return json.loads(s) if s else None
    except Exception:
        return None


# =========================
# SafeLinks 还原
# =========================
def unwrap_safelinks(u: str) -> str:
    if not u:
        return ""
    u = str(u).strip().strip('"').strip("'")
    try:
        pu = urlparse(u)
        host = (pu.netloc or "").lower()
        if "safelinks" in host:
            qs = parse_qs(pu.query)
            raw = (qs.get("url", [""])[0] or qs.get("destination", [""])[0])
            if raw:
                v = raw
                for _ in range(3):
                    nv = unquote(v)
                    if nv == v:
                        break
                    v = nv
                return v
        return u
    except Exception:
        return u


# =========================
# HTTP 抓取
# =========================
async def fetch_http(client: httpx.AsyncClient, url: str) -> tuple[dict, str | None]:
    last_err = None
    for attempt in range(RETRY_HTTP + 1):
        try:
            r = await client.get(url)
            info = {
                "mode": "http",
                "status_code": r.status_code,
                "content_type": r.headers.get("content-type", ""),
                "final_url": str(r.url),
            }
            if r.status_code >= 400:
                raise httpx.HTTPStatusError(f"bad status {r.status_code}", request=r.request, response=r)
            return info, r.text
        except Exception as e:
            last_err = e
            await asyncio.sleep(1.2 * (attempt + 1))
    return {"mode": "http", "error": f"{type(last_err).__name__}: {last_err}"}, None


async def fetch_http_bytes(client: httpx.AsyncClient, url: str):
    last_err = None
    for attempt in range(RETRY_HTTP + 1):
        try:
            r = await client.get(url)
            info = {
                "mode": "http",
                "status_code": r.status_code,
                "content_type": r.headers.get("content-type", ""),
                "final_url": str(r.url),
            }
            if r.status_code >= 400:
                raise httpx.HTTPStatusError(f"bad status {r.status_code}", request=r.request, response=r)
            return info, r.content, r.headers
        except Exception as e:
            last_err = e
            await asyncio.sleep(1.2 * (attempt + 1))
    return {"mode": "http", "error": f"{type(last_err).__name__}: {last_err}"}, None, None


# =========================
# Playwright 渲染兜底（方案 B：channel 优先，回退 Chromium）
# =========================
def _launch_browser(p):
    """
    优先用 BROWSER_CHANNEL（默认 msedge）启动系统浏览器；
    若启动失败（未安装该 channel），自动回退到 Playwright 管理的 Chromium。
    """
    kwargs = {
        "headless": True,
        "args": ["--no-sandbox", "--ignore-certificate-errors"],
        "timeout": TIMEOUT_S * 1000,
    }

    if BROWSER_CHANNEL:
        try:
            browser = p.chromium.launch(channel=BROWSER_CHANNEL, **kwargs)
            print(f"✅ 使用系统浏览器 channel='{BROWSER_CHANNEL}'")
            return browser
        except Exception as e:
            print(f"⚠️  channel='{BROWSER_CHANNEL}' 启动失败（{e}），回退到 Playwright 管理的 Chromium")

    # 回退：Playwright 自带 Chromium（需事先运行 python -m playwright install chromium）
    browser = p.chromium.launch(**kwargs)
    print("✅ 使用 Playwright 管理的 Chromium（回退）")
    return browser


def _render_sync(url: str, timeout_s: int) -> tuple[dict, str | None]:
    """
    Playwright 渲染：必须在 sync_playwright() 的上下文里完成 browser.close()
    否则退出 with 后 Playwright 已 stop，再 close 会报 Event loop is closed
    """
    try:
        with sync_playwright() as p:
            browser = _launch_browser(p)
            try:
                page = browser.new_page()
                page.goto(url, wait_until="domcontentloaded", timeout=timeout_s * 1000)
                page.wait_for_timeout(800)
                html = page.content()
                return {"mode": "render", "status_code": 200, "content_type": "text/html", "final_url": page.url}, html
            finally:
                # ✅ 一定要在 with 内 close
                try:
                    browser.close()
                except Exception:
                    pass

    except Exception as e:
        return {"mode": "render", "error": f"{type(e).__name__}: {e}"}, None


async def fetch_render_threaded(url: str, timeout_s: int) -> tuple[dict, str | None]:
    return await asyncio.to_thread(_render_sync, url, timeout_s)


# =========================
# 读 Excel + 去重
# =========================
def load_rows() -> list[dict]:
    df = pd.read_excel(INPUT_XLSX, sheet_name=SHEET_NAME, engine="openpyxl")

    need = [COL_SUBJECT, COL_TIME, COL_URL]
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise ValueError(f"缺失列：{missing}，当前列：{list(df.columns)}")

    df[COL_URL] = df[COL_URL].map(norm_url)
    df = df[df[COL_URL].astype(bool)]
    df = df.drop_duplicates(subset=[COL_URL], keep="first")
    return df.to_dict(orient="records")


# =========================
# 单条处理
# =========================
async def process_one(row: dict, client: httpx.AsyncClient, sem: asyncio.Semaphore):
    async with sem:
        email_subject = str(row.get(COL_SUBJECT, "") or "")
        email_time = normalize_email_time(row.get(COL_TIME, ""))
        url = norm_url(row.get(COL_URL, ""))

        rec_id = sha_id(url)
        base = {
            "id": rec_id,
            "email_subject": email_subject,
            "email_time": email_time,
            "url": url,
            "domain": domain(url),
            "fetched_at": now_iso(),
        }

        if not url:
            await write_ndjson(OUT_FAIL, {**base, "error": "empty_url"})
            return

        # 1) 先 HTTP
        http_info, html = await fetch_http(client, url)
        if html:
            extracted = trafi_extract(html, url)
            text = (extracted or {}).get("text") if extracted else ""
            if extracted and len(str(text).strip()) >= MIN_TEXT_LEN:
                await write_ndjson(OUT_OK, {**base, "fetch": {**http_info, "error": None}, "extracted": extracted})
                return

        # 2) 再 Render 兜底
        render_info, r_html = await fetch_render_threaded(url, TIMEOUT_S)
        if r_html:
            extracted = trafi_extract(r_html, url)
            text = (extracted or {}).get("text") if extracted else ""
            if extracted and len(str(text).strip()) >= MIN_TEXT_LEN:
                await write_ndjson(OUT_OK, {**base, "fetch": {**render_info, "error": None}, "extracted": extracted})
                return

        await write_ndjson(OUT_FAIL, {
            **base,
            "fetch": {"http": http_info, "render": render_info},
            "error": "extract_failed_or_too_short"
        })


# =========================
# 主入口 main()
# =========================
async def main():
    os.makedirs(OUT_DIR, exist_ok=True)

    for p in [OUT_OK, OUT_FAIL]:
        p.write_text("", encoding="utf-8")


    rows = load_rows()
    print(f"Loaded unique URLs: {len(rows)}")

    sem = asyncio.Semaphore(MAX_CONCURRENCY)

    async with httpx.AsyncClient(
        headers=DEFAULT_HEADERS,
        follow_redirects=True,
        timeout=httpx.Timeout(TIMEOUT_S),
    ) as client:

        for i in range(0, len(rows), BATCH_SIZE):
            chunk = rows[i:i + BATCH_SIZE]
            await asyncio.gather(*[process_one(r, client, sem) for r in chunk])
            print(f"Done {min(i + BATCH_SIZE, len(rows))}/{len(rows)}")

    print("Finished main().")


# =========================
# 企业证书 verify context + 编码修复
# =========================
def make_verify_context():
    try:
        import truststore
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    except Exception:
        ctx = ssl.create_default_context()
        ctx.load_default_certs()
        return ctx


_charset_re = re.compile(br'charset\s*=\s*["\']?\s*([a-zA-Z0-9_\-]+)', re.I)
_xml_enc_re = re.compile(br'encoding\s*=\s*["\']\s*([a-zA-Z0-9_\-]+)\s*["\']', re.I)

def _extract_charset_from_headers(headers: httpx.Headers):
    ct = headers.get("content-type") or ""
    m = re.search(r"charset\s*=\s*([^\s;]+)", ct, flags=re.I)
    return m.group(1).strip().strip('"').strip("'") if m else None

def _extract_charset_from_meta(content_bytes: bytes):
    head = content_bytes[:4096]
    m = _charset_re.search(head)
    if m:
        try:
            return m.group(1).decode("ascii", errors="ignore").lower()
        except Exception:
            return None
    m2 = _xml_enc_re.search(head)
    if m2:
        try:
            return m2.group(1).decode("ascii", errors="ignore").lower()
        except Exception:
            return None
    return None

def decode_html_bytes(content_bytes: bytes, headers: httpx.Headers):
    enc = _extract_charset_from_headers(headers) or _extract_charset_from_meta(content_bytes)

    if not enc:
        try:
            from charset_normalizer import from_bytes
            best = from_bytes(content_bytes).best()
            enc = (best.encoding if best else None)
        except Exception:
            enc = None

    if not enc:
        try:
            import chardet
            enc = chardet.detect(content_bytes).get("encoding")
        except Exception:
            enc = None

    if not enc:
        enc = "utf-8"

    enc = enc.lower()
    if enc in ("gb2312", "gbk"):
        enc = "gb18030"

    try:
        return content_bytes.decode(enc, errors="replace"), enc
    except Exception:
        return content_bytes.decode("utf-8", errors="replace"), "utf-8_fallback"


# =========================
# 重试 failures.ndjson
# =========================
FAIL_IN   = OUT_FAIL
FAIL_OUT  = OUT_FAIL
ARTICLES  = OUT_OK
OUT_DIR2  = os.path.dirname(FAIL_IN)
FAIL_TMP  = os.path.join(OUT_DIR2, "failures._tmp.ndjson")


async def process_one_retry(rec: dict, client: httpx.AsyncClient, sem: asyncio.Semaphore,
                            counters: dict, counter_lock: asyncio.Lock):
    async with sem:
        url0 = rec.get("url", "") or ""
        url1 = unwrap_safelinks(url0) if "safelinks" in str(url0).lower() else url0
        url = norm_url(url1)

        if not url:
            fail_obj = {**rec, "url": url, "domain": domain(url), "error": rec.get("error") or "empty_url"}
            await write_ndjson(FAIL_TMP, fail_obj)
            async with counter_lock:
                counters["fail"] += 1
            return

        rec_id = str(rec.get("id") or sha_id(url))

        base = {
            "id": rec_id,
            "email_subject": str(rec.get("email_subject", "") or ""),
            "email_time": str(rec.get("email_time", "") or ""),
            "url": url,
            "domain": domain(url),
            "fetched_at": now_iso(),
        }

        fetch_info, content_bytes, headers = await fetch_http_bytes(client, url)
        if not content_bytes:
            fail_obj = {**rec, **base, "fetch": {"http": fetch_info}, "error": rec.get("error") or "http_fetch_failed"}
            await write_ndjson(FAIL_TMP, fail_obj)
            async with counter_lock:
                counters["fail"] += 1
            return

        html_text, enc_used = decode_html_bytes(content_bytes, headers or httpx.Headers())
        fetch_info = {**fetch_info, "encoding_used": enc_used}

        extracted = trafi_extract(html_text, url)
        text = (extracted or {}).get("text") if extracted else ""
        if extracted and len(str(text).strip()) >= MIN_TEXT_LEN:
            ok_obj = {**base, "fetch": {**fetch_info, "error": None}, "extracted": extracted}
            await write_ndjson(ARTICLES, ok_obj)
            async with counter_lock:
                counters["ok"] += 1
        else:
            fail_obj = {**rec, **base, "fetch": {"http": fetch_info}, "error": "extract_failed_or_too_short"}
            await write_ndjson(FAIL_TMP, fail_obj)
            async with counter_lock:
                counters["fail"] += 1


async def retry_failures_inplace():
    if not os.path.exists(FAIL_IN):
        raise FileNotFoundError(f"找不到 {FAIL_IN}")

    if os.path.exists(FAIL_TMP):
        os.remove(FAIL_TMP)

    sem = asyncio.Semaphore(MAX_CONCURRENCY)
    verify_ctx = make_verify_context()

    counters = {"ok": 0, "fail": 0, "total": 0}
    counter_lock = asyncio.Lock()

    async with httpx.AsyncClient(
        headers=DEFAULT_HEADERS,
        follow_redirects=True,
        timeout=httpx.Timeout(TIMEOUT_S),
        verify=verify_ctx,
        trust_env=True,
    ) as client:

        tasks = []
        with open(FAIL_IN, "r", encoding="utf-8") as fin:
            for line in fin:
                line = line.strip()
                if not line:
                    continue
                try:
                    rec = json.loads(line)
                except Exception:
                    continue

                counters["total"] += 1
                tasks.append(process_one_retry(rec, client, sem, counters, counter_lock))

                if len(tasks) >= BATCH_SIZE:
                    await asyncio.gather(*tasks)
                    tasks.clear()

        if tasks:
            await asyncio.gather(*tasks)

    if os.path.exists(FAIL_TMP):
        os.replace(FAIL_TMP, FAIL_OUT)
    else:
        with open(FAIL_OUT, "w", encoding="utf-8") as f:
            pass

    print(f"Retry done. total={counters['total']}, ok={counters['ok']}, still_fail={counters['fail']}")
    print("articles.ndjson ->", ARTICLES)
    print("failures.ndjson ->", FAIL_OUT)


def has_any_json_line(path: str) -> bool:
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        return False
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                json.loads(line)
                return True
            except Exception:
                continue
    return False


async def run_all():
    await main()

    if has_any_json_line(OUT_FAIL):
        print("[INFO] failures.ndjson has valid JSON record(s), start retry...")
        await retry_failures_inplace()
    else:
        print("[INFO] failures.ndjson missing/empty/or no valid JSON lines, skip retry.")


if __name__ == "__main__":

    asyncio.run(run_all())
