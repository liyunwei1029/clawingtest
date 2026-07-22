# notify_failures.py
# -*- coding: utf-8 -*-
from pathlib import Path
import os
import json
from datetime import datetime
from urllib.parse import urlparse
import pythoncom
import win32com.client as win32


BASE_DIR = Path(__file__).resolve().parent
FAILURES_PATH = BASE_DIR / "output" / "failures.ndjson"
# MAIL_TO = "yun-wei.li@basf.com;guo-liang.wang@basf.com"
MAIL_TO = "yun-wei.li@basf.com"

# 不再发送来自这些域名的失败链接（例如 Databricks 内部测试域名）
SKIP_DOMAINS = {
    "news-viewer-5728265294937923.3.azure.databricksapps.com",
}


def iter_ndjson(path: str):
    """逐行读取 ndjson，返回可解析的 JSON dict"""
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if not s:
                continue
            try:
                yield json.loads(s)
            except Exception:
                continue


def has_any_json_record(path: str) -> bool:
    """是否至少存在 1 条合法 JSON 记录"""
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        return False
    for _ in iter_ndjson(path):
        return True
    return False


def should_skip_url(url: str) -> bool:
    """判断该 URL 是否属于已知要跳过的域名"""
    if not url:
        return False
    host = urlparse(str(url).strip()).netloc.lower()
    return host in SKIP_DOMAINS


def build_mail(subject_date: str, records: list[dict]) -> tuple[str, str]:
    """返回 (邮件主题, HTML正文)"""
    mail_subject = f"{subject_date}失败链接"

    lines = []
    skipped = 0

    for r in records:
        email_subject = str(r.get("email_subject", "") or "")
        email_time = str(r.get("email_time", "") or "")
        url = str(r.get("url", "") or "")

        if should_skip_url(url):
            skipped += 1
            continue

        # 你的数据结构可能是 extracted: {"source-hostname": ...}
        extracted_source = ""
        ex = r.get("extracted")
        if isinstance(ex, dict):
            extracted_source = str(ex.get("source-hostname", "") or "")

        line = (
            f"{subject_date} 邮件主题是 {email_subject} {email_time} "
            f"爬取失败的链接: {url} "
            f"链接来源: {extracted_source}"
        )
        lines.append(line)

    if skipped:
        print(f"[INFO] 已跳过 {skipped} 条来自黑名单域名的失败链接")

    html_body = "<br>".join([f"<p>{x}</p>" for x in lines])
    if not html_body:
        html_body = f"<p>{subject_date} 没有需要发送的失败链接（已全部过滤或无有效记录）。</p>"

    return mail_subject, html_body


def send_outlook_mail(to_addr: str, subject: str, html_body: str):
    """用 Outlook COM 发送邮件"""
    pythoncom.CoInitialize()
    outlook = win32.Dispatch("outlook.application")
    mail = outlook.CreateItem(0)
    mail.To = to_addr
    mail.Subject = subject
    mail.HTMLBody = html_body
    mail.Send()


def main():
    if not has_any_json_record(FAILURES_PATH):
        print("[INFO] failures 文件不存在/为空/无有效JSON记录，不发送邮件。")
        return

    records = list(iter_ndjson(FAILURES_PATH))
    if not records:
        print("[INFO] failures 文件无有效记录，不发送邮件。")
        return

    today = datetime.now().strftime("%Y-%m-%d")
    subject, body = build_mail(today, records)

    send_outlook_mail(MAIL_TO, subject, body)
    print(f"[INFO] 已发送失败告警邮件 -> {MAIL_TO}")


if __name__ == "__main__":
    main()
