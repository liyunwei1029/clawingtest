# -*- coding: utf-8 -*-
import os
import re
import html
import pandas as pd
from pathlib import Path
from datetime import datetime
from playwright.sync_api import sync_playwright

# ===================== 基本配置 =====================
INPUT_EXCEL = "Z_Final_email_with_links.xlsx"
OUT_DIR = Path("Email body and clean clawing")

EMAIL_HTML_COL = "email_body"
CRAWLING_COL = "extracted__text"
TIME_COL = "email_time_x"
SUBJECT_COL = "email_subject"

# ===================== 浏览器配置（方案 B） =====================
# 优先尝试系统安装的 Edge，失败时自动回退到 Playwright 管理的 Chromium
# 如需强制指定其他 channel，可设环境变量：
#   Windows: set BROWSER_CHANNEL=chrome
#   Mac/Linux: export BROWSER_CHANNEL=chrome
# 可选值："msedge" | "chrome" | "" （空字符串 = 直接用 Playwright 自带 Chromium）
BROWSER_CHANNEL = os.environ.get("BROWSER_CHANNEL", "msedge")

# ===================== [NEW] Ledger 配置 =====================
LEDGER_PATH = Path("Email_Index3_ledger.xlsx")
KEY_COLS = [TIME_COL, SUBJECT_COL]

# ===================== 工具函数 =====================
def safe_filename(s: str, max_len=80) -> str:
    if not isinstance(s, str):
        return ""
    s = re.sub(r"[\\/:*?\"<>|]", "_", s)
    return s.strip()[:max_len]

def clean_email_html_preserve_img(raw_html: str) -> str:
    """
    轻度清洗 email_body：
    - 去 Excel / Outlook 垃圾（_x000D_ 等）
    - 保留图片标签（不转纯文本）
    """
    if not isinstance(raw_html, str) or not raw_html.strip():
        return ""

    s = raw_html

    # 1) 多轮反转义
    for _ in range(5):
        new = html.unescape(s)
        if new == s:
            break
        s = new

    # 2) 清 Excel / Outlook 特有垃圾
    s = re.sub(r"_x0{3,}[0-9A-Fa-f]{2}_", "", s)  # _x000D_
    s = re.sub(r"_x005F_", "_", s)

    # 3) 统一换行
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    return s.strip()

def build_full_html(email_html: str, crawling_text: str) -> str:
    """把 邮件HTML + 爬虫文本 拼成一个最终 HTML"""
    email_html = clean_email_html_preserve_img(email_html)

    crawling_block = ""
    if isinstance(crawling_text, str) and crawling_text.strip():
        crawling_block = f"""
        <hr/>
        <h2>爬虫正文内容</h2>
        <pre style="white-space: pre-wrap; font-size: 12px; line-height: 1.5;">{html.escape(crawling_text)}</pre>
        """

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
body {{
  font-family: Arial, "Microsoft YaHei", sans-serif;
  font-size: 12px;
  line-height: 1.5;
}}
img {{
  max-width: 100%;
  height: auto;
}}
</style>
</head>
<body>
{email_html}
{crawling_block}
</body>
</html>
"""

# ===================== [NEW] Ledger 函数 =====================
def make_key(row) -> str:
    """主键 = email_time_x || email_subject"""
    t = str(row.get(TIME_COL, "") or "").strip()
    s = str(row.get(SUBJECT_COL, "") or "").strip()
    return f"{t}||{s}"

def load_ledger() -> pd.DataFrame:
    """读取 ledger；不存在则返回空表"""
    if LEDGER_PATH.exists():
        df_ledger = pd.read_excel(LEDGER_PATH, engine="openpyxl")
        if "key" not in df_ledger.columns and all(c in df_ledger.columns for c in KEY_COLS):
            df_ledger["key"] = df_ledger[TIME_COL].astype(str).str.strip() + "||" + df_ledger[SUBJECT_COL].astype(str).str.strip()
        return df_ledger
    else:
        return pd.DataFrame(columns=[TIME_COL, SUBJECT_COL, "key", "processed_at", "pdf_path"])

# ===================== 浏览器启动（带回退） =====================
def _launch_browser(p):
    """
    优先用 BROWSER_CHANNEL（默认 msedge）启动系统浏览器；
    若启动失败（未安装该 channel），自动回退到 Playwright 管理的 Chromium。
    """
    kwargs = {
        "headless": True,
        "args": ["--no-sandbox", "--ignore-certificate-errors"],
        "timeout": 30000,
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

# ===================== 主流程 =====================
def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    # 1) 读全量输入
    df = pd.read_excel(INPUT_EXCEL, engine="openpyxl")

    # 2) 读 ledger，计算已处理 keys
    df_ledger = load_ledger()
    done_keys = set(df_ledger["key"].dropna().astype(str).str.strip().tolist()) if "key" in df_ledger.columns else set()

    # 3) 找新增行
    df["_key"] = df.apply(make_key, axis=1)
    df_new = df[~df["_key"].isin(done_keys)].copy()

    print(f"✅ 输入总行数: {len(df)}；已处理: {len(done_keys)}；本次新增待处理: {len(df_new)}")

    if df_new.empty:
        print("✅ 没有新增行，退出。")
        return

    # 4) 开始处理（只处理新增行）
    ledger_rows = []

    with sync_playwright() as p:
        browser = _launch_browser(p)
        page = browser.new_page()

        for _, row in df_new.iterrows():
            email_html = str(row.get(EMAIL_HTML_COL, "") or "")
            crawling_text = str(row.get(CRAWLING_COL, "") or "")

            # 两个都空跳过（也不记 ledger）
            if not email_html.strip() and not crawling_text.strip():
                continue

            email_time = safe_filename(str(row.get(TIME_COL, "")))
            subject = safe_filename(str(row.get(SUBJECT_COL, "")))

            pdf_name = f"{email_time}_{subject}_email_body_and_link.pdf"
            pdf_path = OUT_DIR / pdf_name

            html_content = build_full_html(email_html, crawling_text)

            # 生成 PDF（与原逻辑完全一致）
            page.set_content(html_content, wait_until="load")
            page.pdf(
                path=str(pdf_path),
                format="A4",
                margin={"top": "20mm", "bottom": "20mm", "left": "15mm", "right": "15mm"},
                print_background=True,
                display_header_footer=False
            )

            print(f"✅ 已生成：{pdf_path}")

            # 成功后才记录 ledger
            ledger_rows.append({
                TIME_COL: str(row.get(TIME_COL, "") or "").strip(),
                SUBJECT_COL: str(row.get(SUBJECT_COL, "") or "").strip(),
                "key": make_key(row),
                "processed_at": datetime.now().isoformat(timespec="seconds"),
                "pdf_path": str(pdf_path)
            })

        try:
            browser.close()
        except Exception:
            pass

    # 5) 写回 ledger（追加）
    if ledger_rows:
        df_add = pd.DataFrame(ledger_rows)
        df_ledger_out = pd.concat([df_ledger, df_add], ignore_index=True)
        df_ledger_out = df_ledger_out.drop_duplicates(subset=["key"], keep="last")
        df_ledger_out.to_excel(LEDGER_PATH, index=False, engine="openpyxl")
        print(f"✅ Ledger 已更新：{LEDGER_PATH}（新增记录 {len(df_add)} 条）")
    else:
        print("⚠️ 本次没有成功生成任何 PDF，因此 ledger 未更新。")

    print("✅ 本次增量 PDF 生成完成")

if __name__ == "__main__":
    main()
