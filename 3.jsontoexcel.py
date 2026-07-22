# build_articles_excel_and_final.py
# -*- coding: utf-8 -*-

import os
import json
from pathlib import Path
import pandas as pd


def remove_timezone_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in ["email_time", "fetched_at", "extracted__date"]:
        if col not in df.columns:
            continue
        s = pd.to_datetime(df[col], errors="coerce")
        df[col] = s.dt.tz_localize(None)
    return df


def make_unique_columns(df: pd.DataFrame, sep="__dup") -> pd.DataFrame:
    if df is None or df.empty:
        return df
    if not df.columns.duplicated().any():
        return df

    cols = []
    seen = {}
    for c in df.columns:
        c0 = str(c)
        if c0 not in seen:
            seen[c0] = 0
            cols.append(c0)
        else:
            seen[c0] += 1
            cols.append(f"{c0}{sep}{seen[c0]}")
    out = df.copy()
    out.columns = cols
    return out


def read_ndjson(path: Path) -> list[dict]:
    records = []
    if not path.exists():
        raise FileNotFoundError(f"找不到 NDJSON：{path}")
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if not s:
                continue
            try:
                records.append(json.loads(s))
            except Exception:
                continue
    return records


def ndjson_to_articles_xlsx(ndjson_path: Path, out_xlsx: Path, sheet_name: str = "articles") -> bool:
    records = read_ndjson(ndjson_path)
    print(f"[1] Loaded NDJSON records: {len(records)}")

    if not records:
        print("[1] articles.ndjson 为空，本批次跳过 articles.xlsx 更新。")
        return False

    df_new = pd.DataFrame(records)

    if "extracted" in df_new.columns:
        extracted_df = pd.json_normalize(df_new["extracted"]).add_prefix("extracted__")
        df_new_final = pd.concat([df_new.drop(columns=["extracted"]), extracted_df], axis=1)
    else:
        df_new_final = df_new

    if "extracted__text" in df_new_final.columns:
        df_new_final["text_len"] = df_new_final["extracted__text"].fillna("").map(lambda x: len(str(x)))

    for col in ["email_time", "fetched_at", "extracted__date"]:
        if col in df_new_final.columns:
            df_new_final[col] = pd.to_datetime(df_new_final[col], errors="coerce")

    df_new_final = remove_timezone_for_excel(df_new_final)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)

    if out_xlsx.exists():
        try:
            df_old = pd.read_excel(out_xlsx, sheet_name=sheet_name, engine="openpyxl")
            print(f"[1] Loaded existing rows: {len(df_old)}")
        except:
            df_old = pd.DataFrame()
    else:
        df_old = pd.DataFrame()

    df_old = make_unique_columns(df_old)
    df_all = pd.concat([df_old, df_new_final], ignore_index=True, sort=False)

    with pd.ExcelWriter(out_xlsx, engine="openpyxl", mode="w") as writer:
        df_all.to_excel(writer, sheet_name=sheet_name, index=False)

    print("[1] ✅ articles.xlsx 完成")
    return True



def to_time_key(series: pd.Series) -> pd.Series:
    dt = pd.to_datetime(series, errors="coerce")
    try:
        if getattr(dt.dt, "tz", None) is not None:
            dt = dt.dt.tz_convert(None)
    except:
        pass
    return dt.dt.strftime("%Y-%m-%d %H:%M:%S")


def build_final_excel(
    email_index0_path: str,   # ✅ 已改
    email_sheet: str,
    articles_xlsx_path: str,
    articles_sheet: str,
    out_path: str,
    out_sheet: str = "final"
):

    ARTICLE_COLS = [
        "email_subject",
        "email_time",
        "url",
        "fetched_at",
        "extracted__title",
        "extracted__author",
        "extracted__text",
        "extracted__image",
        "extracted__filedate",
        "extracted__source-hostname",
        "extracted__excerpt",
    ]

    # ✅ 读取 Email_Index0（核心改动）
    a = pd.read_excel(email_index0_path, sheet_name=email_sheet, engine="openpyxl")

    c = pd.read_excel(
        articles_xlsx_path,
        sheet_name=articles_sheet,
        engine="openpyxl",
        usecols=lambda x: x in ARTICLE_COLS
    )

    # key
    a["email_subject"] = a["email_subject"].astype(str).str.strip()
    a["email_time_key"] = to_time_key(a["email_time"])

    c["email_subject"] = c["email_subject"].astype(str).str.strip()
    c["email_time_key"] = to_time_key(c["email_time"])

    # link_count
    c_valid = c[c["url"].notna() & (c["url"].astype(str).str.strip() != "")]

    link_count = (
        c_valid.groupby(["email_subject", "email_time_key"])["url"]
        .size()
        .reset_index(name="link_count")
    )

    a2 = a.merge(link_count, on=["email_subject", "email_time_key"], how="left")
    a2["link_count"] = a2["link_count"].fillna(0).astype(int)

    final = a2.merge(c, on=["email_subject", "email_time_key"], how="left")

    final = final.drop(columns=["email_time_y"], errors="ignore")

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    final.to_excel(out_path, sheet_name=out_sheet, index=False)

    print("[2] ✅ final 文件已生成:", out_path)


def safe_remove(path: str):
    try:
        if os.path.exists(path):
            os.remove(path)
            print("[3] Removed:", path)
    except Exception as e:
        print("[3] Remove failed:", path, e)


def main():
    BASE_DIR = Path(__file__).resolve().parent

    NDJSON_PATH = BASE_DIR / "output" / "articles.ndjson"
    OUT_XLSX = BASE_DIR / "output" / "articles.xlsx"

    PATH_A = BASE_DIR / "Email_Index0.xlsx"
    SHEET_A = "email_index"

    PATH_C = OUT_XLSX
    SHEET_C = "articles"

    OUT_PATH = BASE_DIR / "Z_Final_email_with_links.xlsx"

    TMP_LINKS = BASE_DIR / "links.xlsx"
    TMP_EMAIL_WITH_LINKS = BASE_DIR / "Email_Index_with_links.xlsx"

    ndjson_to_articles_xlsx(NDJSON_PATH, OUT_XLSX)

    build_final_excel(
        str(PATH_A),
        SHEET_A,
        str(PATH_C),
        SHEET_C,
        str(OUT_PATH)
    )

    safe_remove(str(TMP_LINKS))
    safe_remove(str(TMP_EMAIL_WITH_LINKS))



if __name__ == "__main__":
    main()