# -*- coding: utf-8 -*-
"""
test.py / 1.clean.py
- 读取 Email_Index0.xlsx / Email_Index1.xlsx
- 只对 clawling = N 的邮件提取链接
- 输出：
    1) Email_Index_with_links.xlsx （每封邮件一个 link_list + link_count）
    2) links.xlsx （一 link 一行，按 subject+time 展开）
- 同时把本次处理过的记录在 Email_Index1.xlsx 里标记 clawling=Y
"""

import re
import html
import pandas as pd
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote, urlunparse


# =========================================================
# 路径
# =========================================================

BASE_DIR = Path(__file__).resolve().parent
INDEX0 = BASE_DIR / "Email_Index0.xlsx"
INDEX1 = BASE_DIR / "Email_Index1.xlsx"
SHEET  = "email_index"
OUT_PATH1 = BASE_DIR / "Email_Index_with_links.xlsx"
OUT_PATH2 = BASE_DIR / "links.xlsx"

# =========================================================
# 可调开关：是否保留“站点首页/根链接”
# False = 默认丢掉 https://domain/ 或 https://domain/index.html 这种
# =========================================================
KEEP_ROOT_URL = False

# =========================================================
# URL 抽取 + 清洗（只保留“可爬取目标链接”）
# =========================================================
TRAILING_PUNCT = ".,;:!?，。；：！？）)]】》〉”’\"'"

# 更严格：避免把 rn/中文/正文吞进 URL
URL_PATTERN = re.compile(
    r'(?i)\b('
    r'https?://[^\s<>"\'\u3000（）()【】\[\]]+'
    r'|www\.[^\s<>"\'\u3000（）()【】\[\]]+'
    r')'
)

# 精确噪音（HTML namespace 等）
BLACKLIST_EXACT = {
    "http://www.w3.org/1999/xhtml",
    "https://www.w3.org/1999/xhtml",
}

# 域名级黑名单（后缀匹配）
BLACKLIST_DOMAINS = {
    # images / tracking / namespaces
    "aka.ms",
    "mmbiz.qpic.cn",
    "qpic.cn",
    "schema.org",
    "www.w3.org",


    # 1) 排除 SharePoint/OneDrive/Graph/Microsoft
    "sharepoint.com",
    "sharepoint.cn",
    "onedrive.live.com",
    "graph.microsoft.com",
    "microsoft.com",

    # 3) BASF（法务/隐私链接/登录页）
    "basf.com",
    "money.udn.com",
}

# 前缀噪音（邮件内嵌图片等）
BLACKLIST_PREFIX = ("cid:",)

# 丢弃根链接/首页
ROOT_PATHS = {
    "", "/", "/index.html", "/index.htm", "/default.html", "/default.htm",
    "/home", "/home/", "/homepage", "/homepage/",
}

# 2/3) 路径级黑名单（精准，不误伤同域其他文章）
BLACKLIST_PATH_KEYWORDS = {
    # 2) CCF 栏目/目录页
    "/informs/",
    "/informs/spandex.html",

    # 3) BASF data-protection 固定页
    "/global/en/legal/data-protection-at-basf",
    "/legal/data-protection",
}


def unwrap_safelinks(url: str) -> str:
    """解 Outlook SafeLinks：?url= 或 ?destination="""
    if not url:
        return ""
    if "safelinks.protection.outlook.com" not in url:
        return url
    try:
        qs = parse_qs(urlparse(url).query)
        raw = (qs.get("url", [None])[0] or qs.get("destination", [None])[0])
        if raw:
            v = raw
            for _ in range(3):
                nv = unquote(v)
                if nv == v:
                    break
                v = nv
            return v
    except Exception:
        pass
    return url


def _hard_truncate_url(u: str) -> str:
    """
    关键修复点（需求 4）：
    防止 URL 后面把 rn/中文/换行等正文吞进去。
    只要遇到中文、控制符、换行 tab 之类，立刻截断。
    """
    if not u:
        return ""
    # 遇到中文(常用范围) / CRLF / TAB 立刻切断
    u = re.split(r'[\u4e00-\u9fff\r\n\t]', u)[0]
    return u


def canonicalize_url(u: str) -> str:
    """
    规范化：
    - 去 HTML 转义
    - 清理反斜杠残留
    - 截断“URL吞正文”的尾巴（修复 rn中文）
    - 去尾部标点
    - 解 safelinks
    - 去 fragment
    """
    if not u:
        return ""

    u = html.unescape(str(u))
    u = u.replace("\\", "")

    # ✅ 修复：截断 URL 被拼接的正文（rn/中文等）
    u = _hard_truncate_url(u)

    u = u.strip().strip(TRAILING_PUNCT)

    # www. 开头补协议
    if u.lower().startswith("www."):
        u = "https://" + u

    # 解 SafeLinks
    u = unwrap_safelinks(u)

    # 去掉 fragment (#...)
    try:
        p = urlparse(u)
        u = urlunparse((p.scheme, p.netloc, p.path, p.params, p.query, ""))
    except Exception:
        pass

    return u


def is_noise_or_unusable(u: str) -> bool:
    """过滤 HTML 噪音 + 不可用链接（SharePoint/目录页/法务等）"""
    if not u:
        return True

    # 前缀噪音（cid:）
    for pref in BLACKLIST_PREFIX:
        if u.lower().startswith(pref):
            return True

    # 精确噪音
    if u in BLACKLIST_EXACT:
        return True

    # parse
    try:
        p = urlparse(u)
    except Exception:
        return True

    host = (p.netloc or "").lower()
    path = (p.path or "").lower()
    query = (p.query or "").strip()

    # 域名黑名单：host 以某后缀结尾就拦
    for d in BLACKLIST_DOMAINS:
        if host.endswith(d):
            return True

    # 路径黑名单：包含关键路径就拦（精准过滤目录页 / 法务页）
    for kw in BLACKLIST_PATH_KEYWORDS:
        if kw in path:
            return True

    # 过滤明显的图片/静态资源
    if path.endswith((".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".ico")):
        return True

    # 根路径过滤（可选）
    if (not KEEP_ROOT_URL) and (path in ROOT_PATHS) and (query == ""):
        return True

    return False


def unique_keep_order(seq):
    """去重但保持原顺序"""
    seen = set()
    out = []
    for x in seq:
        if not x:
            continue
        if x in seen:
            continue
        seen.add(x)
        out.append(x)
    return out


def extract_links(text):
    """
    从（可能是 HTML/纯文本/混合）的 email_body 中，
    只抽“可爬取目标链接”，并在邮件内去重。
    """
    if text is None or (isinstance(text, float) and pd.isna(text)):
        return []

    s = str(text)

    # 把 \\r\\n 等转义还原成真实换行（帮助截断）
    s = s.replace("\\r\\n", "\n").replace("\\n", "\n").replace("\\t", "\t")

    candidates = URL_PATTERN.findall(s)

    cleaned = []
    for raw in candidates:
        u = canonicalize_url(raw.strip())
        if is_noise_or_unusable(u):
            continue
        cleaned.append(u)

    return unique_keep_order(cleaned)


# =========================================================
# 时间统一（和你原脚本保持一致：转 UTC + 统一格式）
# =========================================================
def norm_dt_to_slash(s: pd.Series) -> pd.Series:
    dt = pd.to_datetime(s, errors="coerce", utc=True)
    # 统一 ISO 字符串（保留时区）
    return dt.dt.strftime("%Y-%m-%dT%H:%M:%S+00:00")


def prep_df(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=SHEET, engine="openpyxl")

    # 确保关键列存在
    for col in ["email_subject", "email_time"]:
        if col not in df.columns:
            raise ValueError(f"缺少列：{col}")

    if "clawling" not in df.columns:
        df["clawling"] = "N"

    df["email_time"] = norm_dt_to_slash(df["email_time"])
    return df


# =========================================================
# 主流程
# =========================================================
def main():
    df0 = prep_df(INDEX0)
    df1 = prep_df(INDEX1) if Path(INDEX1).exists() else df0.head(0).copy()

    # Index0 基于 subject+time 去重
    df0 = df0.drop_duplicates(subset=["email_subject", "email_time"], keep="last").copy()

    # 增量追加：Index0 有但 Index1 没有的 -> 加入 Index1
    k0 = df0["email_subject"].astype(str).str.strip() + "||" + df0["email_time"].astype(str)
    k1 = df1["email_subject"].astype(str).str.strip() + "||" + df1["email_time"].astype(str)
    new_rows = df0.loc[~k0.isin(set(k1.dropna())), :].copy()
    df1_all = pd.concat([df1, new_rows], ignore_index=True)

    print(f"Index0={len(df0)}  Index1原有={len(df1)}  本次追加={len(new_rows)}  合并后={len(df1_all)}")

    # 只处理 clawling = N
    todo = df1_all["clawling"].fillna("").astype(str).str.strip().str.upper().eq("N")
    df_todo = df1_all.loc[todo].drop_duplicates(subset=["email_subject", "email_time"], keep="last").copy()
    print("待处理 clawling=N 行数：", len(df_todo))

    if df_todo.empty:
        print("✅ 没有待处理记录")
        return

    if "email_body" not in df_todo.columns:
        raise ValueError("缺少 email_body 列，无法提取链接。")

    # 核心：抽 link（邮件内去重）
    df_todo["link_list"] = df_todo["email_body"].apply(extract_links)
    df_todo["link_count"] = df_todo["link_list"].str.len()

    # explode -> 一 link 一行
    df_links = (
        df_todo[["email_subject", "email_time", "link_list"]]
        .explode("link_list")
        .rename(columns={"link_list": "link"})
    )

    # 清理空值
    df_links = df_links[df_links["link"].notna() & (df_links["link"].astype(str).str.strip() != "")].copy()

    # 全表去重：同一封邮件重复 link 只保留一行
    before = len(df_links)
    df_links["link"] = df_links["link"].astype(str).str.strip()
    df_links = df_links.drop_duplicates(subset=["email_subject", "email_time", "link"], keep="first")
    after = len(df_links)
    print(f"links 去重：{before} -> {after}（去掉 {before-after} 条重复）")

    # 输出
    Path(OUT_PATH1).parent.mkdir(parents=True, exist_ok=True)
    df_todo.to_excel(OUT_PATH1, index=False, sheet_name="original_with_link_count")
    df_links.to_excel(OUT_PATH2, index=False, sheet_name="links_exploded")
    print("✅ 已输出：")
    print(" -", OUT_PATH1)
    print(" -", OUT_PATH2)

    # 标记 clawling=Y（本次处理过的 subject+time）
    proc_keys = set(df_todo["email_subject"].astype(str).str.strip() + "||" + df_todo["email_time"].astype(str))
    all_keys = df1_all["email_subject"].astype(str).str.strip() + "||" + df1_all["email_time"].astype(str)
    df1_all.loc[all_keys.isin(proc_keys), "clawling"] = "Y"

    df1_all.to_excel(INDEX1, index=False, sheet_name=SHEET)
    print("✅ 已更新并写回 Email_Index1.xlsx（Index0 不改）")

if __name__ == "__main__":
    main()
