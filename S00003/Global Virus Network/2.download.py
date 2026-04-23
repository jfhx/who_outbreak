#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
GVN detail extractor (NO argparse)

Input CSV columns expected (at least):
- URL
- Title (optional but recommended as fallback)
- Date  (optional but recommended as fallback)

Output fields:
(data_source, source_url, ItemDefaultUrl, Title, PublicationDateAndTime, FormattedDate,
 regionscountries, EmergencyEvent, page_title, full_text, sections_json,
 image_urls, image_files)

Images are downloaded into one folder.

You only need to edit CONFIG section.
"""

import os
import re
import csv
import json
import time
import hashlib
from collections import Counter
from datetime import datetime
from typing import Any, Dict, List, Tuple
from urllib.parse import urlparse, urljoin, unquote

import requests
import pandas as pd
from bs4 import BeautifulSoup


# =========================
# 0) CONFIG 你只需要改这里
# =========================
INPUT_CSV = r"gvn_news_now.csv"  # TODO 改成你的路径
OUTDIR = r"./gvn_detail_out"  # 输出目录
SLEEP_SEC = 0.3              # 每条请求间隔（防止被限流）
MAX_N = 0                    # 0=全部；>0=只跑前 N 条

DOWNLOAD_IMAGES = True       # 是否下载图片
IMG_DIR = os.path.join(OUTDIR, "downloads", "images")
STATUS_XLSX = r"./data_collection_status.xlsx"
FAILURE_LOG_JSONL = os.path.join(OUTDIR, "gvn_news_failure_log.jsonl")

DATA_SOURCE_NAME = "GVN_news"
DATA_TYPE_NAME = "非结构化"
FETCH_METHOD_NAME = "爬取"
UPDATE_CYCLE_NAME = "一周"

TIMEOUT = 40
RETRY = 4

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)


# =========================
# 1) Utils
# =========================
def safe_mkdir(p: str):
    os.makedirs(p, exist_ok=True)


def norm_space(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def iso_to_formatted(dt_str: str) -> str:
    """
    Convert ISO-like datetime string to "DD Mon YYYY" if possible.
    """
    if not dt_str:
        return ""
    dt_str = dt_str.strip()
    # 如果输入本来就是 "3 February 2026" 这种，也直接返回
    if re.search(r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\b", dt_str, re.I):
        return dt_str
    try:
        dt = datetime.fromisoformat(dt_str)
        return dt.strftime("%d %b %Y")
    except Exception:
        return ""


def request_with_retry(session: requests.Session, url: str, stream=False):
    last_err = None
    for k in range(RETRY):
        try:
            r = session.get(
                url,
                timeout=TIMEOUT,
                headers={
                    "User-Agent": UA,
                    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                },
                stream=stream,
            )
            if r.status_code in (429, 500, 502, 503, 504):
                time.sleep(1.2 * (k + 1))
                continue
            r.raise_for_status()
            return r
        except Exception as e:
            last_err = e
            time.sleep(1.2 * (k + 1))
    raise RuntimeError(f"Failed GET: {url}\n{last_err}")


def extract_meta(soup: BeautifulSoup, prop: str = None, name: str = None) -> str:
    if prop:
        tag = soup.find("meta", attrs={"property": prop})
        if tag and tag.get("content"):
            return norm_space(tag.get("content"))
    if name:
        tag = soup.find("meta", attrs={"name": name})
        if tag and tag.get("content"):
            return norm_space(tag.get("content"))
    return ""


def find_main_article_container(soup: BeautifulSoup):
    """
    Common WP containers
    """
    for sel in [
        "article",
        "main",
        "div.entry-content",
        "div.wp-block-post-content",
        "div.content-area",
    ]:
        node = soup.select_one(sel)
        if node:
            return node
    return soup.body or soup


def collect_categories_tags(soup: BeautifulSoup) -> list:
    out = set()

    # WP: rel="category tag" / rel="tag"
    for a in soup.select('a[rel="category tag"], a[rel="tag"]'):
        t = norm_space(a.get_text(" ", strip=True))
        if t:
            out.add(t)

    # meta keywords
    kw = extract_meta(soup, name="keywords")
    if kw:
        for x in kw.split(","):
            x = norm_space(x)
            if x:
                out.add(x)

    return sorted(out)


def extract_full_text(article_node: BeautifulSoup) -> str:
    for t in article_node.find_all(["script", "style", "noscript"]):
        t.decompose()
    text = article_node.get_text("\n", strip=True)
    lines = [norm_space(x) for x in text.split("\n")]
    lines = [x for x in lines if x]
    return "\n".join(lines)


def extract_sections(article_node: BeautifulSoup, base_url: str):
    """
    sections_json: list of {heading, text, links, images}
    """
    sections = []
    current = {"heading": "", "text_parts": [], "links": set(), "images": set()}

    def flush():
        nonlocal current
        heading = norm_space(current["heading"])
        text = norm_space(" ".join(current["text_parts"]))
        links = sorted(current["links"])
        images = sorted(current["images"])
        if heading or text or links or images:
            sections.append(
                {
                    "heading": heading,
                    "text": text,
                    "links": links,
                    "images": images,
                }
            )
        current = {"heading": "", "text_parts": [], "links": set(), "images": set()}

    for el in article_node.find_all(
        ["h1", "h2", "h3", "h4", "p", "li", "blockquote", "figure", "img", "a"],
        recursive=True,
    ):
        if el.name in ("h1", "h2", "h3", "h4"):
            flush()
            current["heading"] = el.get_text(" ", strip=True)
            continue

        if el.name in ("p", "li", "blockquote"):
            txt = norm_space(el.get_text(" ", strip=True))
            if txt:
                current["text_parts"].append(txt)

            for a in el.find_all("a"):
                href = a.get("href") or ""
                if href:
                    current["links"].add(urljoin(base_url, href))

            for img in el.find_all("img"):
                src = img.get("src") or img.get("data-src") or ""
                if src:
                    current["images"].add(urljoin(base_url, src))

        if el.name == "img":
            src = el.get("src") or el.get("data-src") or ""
            if src:
                current["images"].add(urljoin(base_url, src))

        if el.name == "a":
            href = el.get("href") or ""
            if href:
                current["links"].add(urljoin(base_url, href))

    flush()
    return sections


def extract_image_urls(soup: BeautifulSoup, base_url: str) -> list:
    urls = set()
    for img in soup.find_all("img"):
        src = img.get("src") or img.get("data-src") or img.get("data-lazy-src") or ""
        if src:
            urls.add(urljoin(base_url, src))
    og = extract_meta(soup, prop="og:image")
    if og:
        urls.add(og)
    return sorted(urls)


def sanitize_filename(name: str, max_len=160) -> str:
    name = unquote(name)
    name = re.sub(r"[\\/:*?\"<>|\r\n]+", "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    if len(name) > max_len:
        root, ext = os.path.splitext(name)
        name = root[: max_len - len(ext)] + ext
    return name or "file"


def guess_ext_from_ct(content_type: str) -> str:
    ct = (content_type or "").lower()
    if "image/jpeg" in ct:
        return ".jpg"
    if "image/png" in ct:
        return ".png"
    if "image/webp" in ct:
        return ".webp"
    if "image/gif" in ct:
        return ".gif"
    return ""


def unique_path(base_dir: str, filename: str) -> str:
    safe_mkdir(base_dir)
    p = os.path.join(base_dir, filename)
    if not os.path.exists(p):
        return p
    root, ext = os.path.splitext(filename)
    for i in range(2, 9999):
        p2 = os.path.join(base_dir, f"{root}__{i}{ext}")
        if not os.path.exists(p2):
            return p2
    h = hashlib.md5(filename.encode("utf-8")).hexdigest()[:8]
    return os.path.join(base_dir, f"{root}__{h}{ext}")


def download_image(session: requests.Session, url: str, out_dir: str) -> Tuple[str, str, str]:
    try:
        r = request_with_retry(session, url, stream=True)
        path = urlparse(url).path
        fname = sanitize_filename(os.path.basename(path))
        if not os.path.splitext(fname)[1]:
            ext = guess_ext_from_ct(r.headers.get("Content-Type", ""))
            if ext:
                fname += ext
        local_path = unique_path(out_dir, fname)
        with open(local_path, "wb") as f:
            for chunk in r.iter_content(chunk_size=1024 * 256):
                if chunk:
                    f.write(chunk)
        return local_path, "", ""
    except Exception as exc:
        return "", type(exc).__name__, str(exc)


def load_processed_urls(out_csv: str) -> set:
    processed = set()
    if not os.path.exists(out_csv) or os.path.getsize(out_csv) == 0:
        return processed

    with open(out_csv, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            url = (row.get("source_url") or row.get("detail_url") or "").strip()
            if url:
                processed.add(url)
    return processed


def prepare_detail_output_df(
    df_out: pd.DataFrame,
    default_data_source: str,
) -> pd.DataFrame:
    df_out = df_out.copy().fillna("")

    if "detail_url" in df_out.columns:
        if "source_url" in df_out.columns:
            source_blank = df_out["source_url"].astype(str).str.strip() == ""
            df_out.loc[source_blank, "source_url"] = df_out.loc[source_blank, "detail_url"]
            df_out = df_out.drop(columns=["detail_url"])
        else:
            df_out = df_out.rename(columns={"detail_url": "source_url"})

    if "data_source" not in df_out.columns:
        df_out.insert(0, "data_source", default_data_source)
    else:
        data_source_blank = df_out["data_source"].astype(str).str.strip() == ""
        df_out.loc[data_source_blank, "data_source"] = default_data_source

    ordered_columns = [
        "data_source",
        "source_url",
        "ItemDefaultUrl",
        "Title",
        "PublicationDateAndTime",
        "FormattedDate",
        "regionscountries",
        "EmergencyEvent",
        "page_title",
        "full_text",
        "sections_json",
        "image_urls",
        "image_files",
    ]
    remaining_columns = [c for c in df_out.columns if c not in ordered_columns]
    selected_columns = [c for c in ordered_columns if c in df_out.columns]
    return df_out[selected_columns + remaining_columns]


def sync_detail_outputs(out_csv: str, out_xlsx: str, default_data_source: str):
    if not os.path.exists(out_csv) or os.path.getsize(out_csv) == 0:
        return

    df_out = pd.read_csv(out_csv, dtype=str).fillna("")
    df_out = prepare_detail_output_df(df_out, default_data_source)
    df_out.to_csv(out_csv, index=False, encoding="utf-8-sig")
    df_out.to_excel(out_xlsx, index=False)


def write_detail_output_xlsx(
    records: List[Dict[str, Any]],
    out_xlsx: str,
    default_data_source: str,
) -> bool:
    if not records:
        return False

    df_out = prepare_detail_output_df(
        pd.DataFrame(records),
        default_data_source,
    )
    df_out.to_excel(out_xlsx, index=False)
    return True


def format_status_date(dt_value) -> str:
    if dt_value is None or pd.isna(dt_value):
        return ""
    ts = pd.Timestamp(dt_value)
    return (
        f"{ts.year}/{ts.month}/{ts.day} "
        f"{ts.hour:02d}:{ts.minute:02d}:{ts.second:02d}"
    )


def build_status_row(
    status: str,
    status_message: str,
    run_time,
    update_count: int,
    total_count: int,
) -> Dict[str, Any]:
    return {
        "数据源": DATA_SOURCE_NAME,
        "数据类型": DATA_TYPE_NAME,
        "调取方式": FETCH_METHOD_NAME,
        "状态": status,
        "状态说明": status_message,
        "更新时间": format_status_date(run_time),
        "更新量": update_count,
        "更新后总量": total_count,
        "更新周期": UPDATE_CYCLE_NAME,
    }


def initialize_failure_log(log_path: str):
    with open(log_path, "w", encoding="utf-8") as fw:
        fw.write("")


def append_jsonl_record(jsonl_path: str, payload: Dict[str, Any]):
    with open(jsonl_path, "a", encoding="utf-8") as fw:
        fw.write(json.dumps(payload, ensure_ascii=False) + "\n")


def append_log_event(
    log_path: str,
    level: str,
    stage: str,
    message: str = "",
    detail_url: str = "",
    title: str = "",
    related_url: str = "",
    error_type: str = "",
    error_message: str = "",
) -> Dict[str, Any]:
    payload = {
        "run_time": format_status_date(pd.Timestamp(datetime.now())),
        "level": level,
        "stage": stage,
        "message": message,
        "detail_url": detail_url,
        "title": title,
        "related_url": related_url,
        "error_type": error_type,
        "error_message": error_message,
    }
    append_jsonl_record(log_path, payload)
    return payload


def log_failure_event(
    log_path: str,
    failure_events: List[Dict[str, Any]],
    stage: str,
    error: Exception = None,
    error_type: str = "",
    error_message: str = "",
    detail_url: str = "",
    title: str = "",
    related_url: str = "",
):
    if error is not None:
        error_type = type(error).__name__
        error_message = str(error)

    payload = append_log_event(
        log_path=log_path,
        level="ERROR",
        stage=stage,
        message=error_message,
        detail_url=detail_url,
        title=title,
        related_url=related_url,
        error_type=error_type,
        error_message=error_message,
    )
    failure_events.append(payload)


def log_info_event(
    log_path: str,
    stage: str,
    message: str,
    detail_url: str = "",
    title: str = "",
    related_url: str = "",
):
    append_log_event(
        log_path=log_path,
        level="INFO",
        stage=stage,
        message=message,
        detail_url=detail_url,
        title=title,
        related_url=related_url,
    )


def summarize_failure_events(
    failure_events: List[Dict[str, Any]],
    has_input_urls: bool,
    planned_update_count: int,
    success_count: int,
) -> str:
    if not has_input_urls:
        return "输入数据为空"
    if planned_update_count == 0 and not failure_events:
        return "本次运行完成，无新增链接"
    if not failure_events:
        return "本次运行完成"

    stage_labels = {
        "detail_page": "详情页抓取失败",
        "download_image": "图片下载失败",
        "run": "任务运行失败",
    }
    stage_counts = Counter(event.get("stage", "") for event in failure_events)
    parts = []

    for stage in ["detail_page", "download_image", "run"]:
        count = stage_counts.get(stage, 0)
        if count:
            parts.append(f"{stage_labels[stage]} {count}条")

    if success_count > 0:
        parts.append(f"成功更新 {success_count}条")

    first_error = failure_events[0] if failure_events else {}
    error_type = (first_error.get("error_type") or "").strip()
    if error_type:
        parts.append(f"首个错误类型：{error_type}")

    return "；".join(parts) if parts else "本次运行未成功"


def write_status_xlsx(status_row: Dict[str, Any], xlsx_path: str):
    columns = [
        "数据源",
        "数据类型",
        "调取方式",
        "状态",
        "状态说明",
        "更新时间",
        "更新量",
        "更新后总量",
        "更新周期",
    ]

    if os.path.exists(xlsx_path):
        existing_df = pd.read_excel(xlsx_path).fillna("")
        if "最近更新" in existing_df.columns and "更新时间" not in existing_df.columns:
            existing_df = existing_df.rename(columns={"最近更新": "更新时间"})
    else:
        existing_df = pd.DataFrame(columns=columns)

    for col in columns:
        if col not in existing_df.columns:
            existing_df[col] = ""

    status_df = pd.concat(
        [existing_df[columns], pd.DataFrame([status_row], columns=columns)],
        ignore_index=True,
    )
    status_df.to_excel(xlsx_path, index=False)


def resolve_final_status(
    has_input_urls: bool,
    planned_update_count: int,
    success_count: int,
    failure_count: int,
) -> str:
    if not has_input_urls:
        return "无数据"
    if failure_count == 0:
        return "成功"
    if planned_update_count == 0:
        return "成功"
    if success_count > 0:
        return "部分成功"
    return "失败"


# =========================
# 2) Parse one detail page
# =========================
def parse_detail(session: requests.Session, detail_url: str, fallback_title: str = "", fallback_dt: str = "") -> dict:
    r = request_with_retry(session, detail_url)
    soup = BeautifulSoup(r.text, "html.parser")

    base_url = "{uri.scheme}://{uri.netloc}".format(uri=urlparse(detail_url))
    item_default_url = urlparse(detail_url).path  # only path

    page_title = norm_space(soup.title.get_text(" ", strip=True)) if soup.title else ""
    title = (
        extract_meta(soup, prop="og:title")
        or norm_space((soup.find("h1").get_text(" ", strip=True) if soup.find("h1") else ""))
        or fallback_title
    )

    # PublicationDateAndTime best-effort
    pub_iso = extract_meta(soup, prop="article:published_time") or extract_meta(soup, name="article:published_time")
    if not pub_iso:
        t = soup.find("time")
        if t and t.get("datetime"):
            pub_iso = norm_space(t.get("datetime"))
    if not pub_iso:
        pub_iso = fallback_dt

    formatted_date = iso_to_formatted(pub_iso) or ""

    # tags/categories -> regionscountries best-effort
    cats = collect_categories_tags(soup)
    regionscountries = ";".join(cats) if cats else ""

    # Not available on GVN pages usually
    emergency_event = ""

    article = find_main_article_container(soup)
    full_text = extract_full_text(article)
    sections = extract_sections(article, base_url)

    image_urls = extract_image_urls(soup, base_url)

    return {
        "source_url": detail_url,
        "ItemDefaultUrl": item_default_url,
        "Title": title or "",
        "PublicationDateAndTime": pub_iso or "",
        "FormattedDate": formatted_date or "",
        "regionscountries": regionscountries,
        "EmergencyEvent": emergency_event,
        "page_title": page_title or "",
        "full_text": full_text or "",
        "sections_json": json.dumps(sections, ensure_ascii=False),
        "image_urls": json.dumps(image_urls, ensure_ascii=False),
    }


# =========================
# 3) Main
# =========================
def main():
    global DATA_SOURCE_NAME

    safe_mkdir(OUTDIR)
    if DOWNLOAD_IMAGES:
        safe_mkdir(IMG_DIR)

    out_csv = os.path.join(OUTDIR, "out_gvn_detail.csv")
    out_xlsx = os.path.join(OUTDIR, "out_gvn_detail.xlsx")
    new_only_xlsx = os.path.join(OUTDIR, "out_gvn_detail_new_links.xlsx")
    out_jsonl = os.path.join(OUTDIR, "out_gvn_detail.jsonl")

    df = pd.read_csv(INPUT_CSV, dtype=str).fillna("")
    if "URL" not in df.columns:
        raise RuntimeError("Input CSV must contain column: URL")
    if "Title" not in df.columns:
        df["Title"] = ""
    if "Date" not in df.columns:
        df["Date"] = ""
    if "data_source" in df.columns:
        input_data_sources = [str(v).strip() for v in df["data_source"].tolist() if str(v).strip()]
        if input_data_sources:
            DATA_SOURCE_NAME = input_data_sources[0]

    session = requests.Session()

    fieldnames = [
        "data_source",
        "source_url",
        "ItemDefaultUrl",
        "Title",
        "PublicationDateAndTime",
        "FormattedDate",
        "regionscountries",
        "EmergencyEvent",
        "page_title",
        "full_text",
        "sections_json",
        "image_urls",
        "image_files",
    ]

    processed_urls = load_processed_urls(out_csv)
    seen_urls = set()
    rows_to_fetch = []
    input_urls = set()

    for _, row in df.iterrows():
        url = row["URL"].strip()
        if not url:
            continue
        input_urls.add(url)
        if url in processed_urls or url in seen_urls:
            continue
        seen_urls.add(url)
        rows_to_fetch.append(row)

    if MAX_N and MAX_N > 0:
        rows_to_fetch = rows_to_fetch[:MAX_N]

    planned_update_count = len(rows_to_fetch)
    existing_total_count = len(processed_urls)
    planned_total_count = existing_total_count + planned_update_count
    has_input_urls = bool(input_urls)
    success_count = 0
    written_count = 0
    failure_events: List[Dict[str, Any]] = []
    new_records: List[Dict[str, Any]] = []
    run_started_at = pd.Timestamp(datetime.now())

    initialize_failure_log(FAILURE_LOG_JSONL)
    start_status_row = build_status_row(
        status="开始",
        status_message="任务已启动",
        run_time=run_started_at,
        update_count=planned_update_count,
        total_count=planned_total_count,
    )
    write_status_xlsx(start_status_row, STATUS_XLSX)

    append_csv = os.path.exists(out_csv) and os.path.getsize(out_csv) > 0
    append_jsonl = os.path.exists(out_jsonl) and os.path.getsize(out_jsonl) > 0

    print(f"[INFO] already processed: {len(processed_urls)}")
    print(f"[INFO] new urls to fetch: {len(rows_to_fetch)}")
    if not rows_to_fetch:
        log_info_event(
            FAILURE_LOG_JSONL,
            stage="new_links",
            message="本次运行没有新增链接，不生成仅新增链接的xlsx表格",
        )
        end_status_row = build_status_row(
            status=resolve_final_status(
                has_input_urls=has_input_urls,
                planned_update_count=planned_update_count,
                success_count=success_count,
                failure_count=len(failure_events),
            ),
            status_message=summarize_failure_events(
                failure_events=failure_events,
                has_input_urls=has_input_urls,
                planned_update_count=planned_update_count,
                success_count=success_count,
            ),
            run_time=pd.Timestamp(datetime.now()),
            update_count=success_count,
            total_count=existing_total_count + written_count,
        )
        write_status_xlsx(end_status_row, STATUS_XLSX)
        sync_detail_outputs(out_csv, out_xlsx, DATA_SOURCE_NAME)
        print("[DONE] no new urls to fetch")
        print(f"[DONE] skipped new-links xlsx: {new_only_xlsx}")
        print(f"[DONE] failure log : {FAILURE_LOG_JSONL}")
        print(f"[DONE] status xlsx: {STATUS_XLSX}")
        return

    csv_mode = "a" if append_csv else "w"
    jsonl_mode = "a" if append_jsonl else "w"

    try:
        with open(out_csv, csv_mode, newline="", encoding="utf-8-sig") as fcsv, open(out_jsonl, jsonl_mode, encoding="utf-8") as fjsonl:
            w = csv.DictWriter(fcsv, fieldnames=fieldnames)
            if not append_csv:
                w.writeheader()

            n = len(rows_to_fetch)
            for idx, row in enumerate(rows_to_fetch, start=1):
                url = row["URL"].strip()
                if not url:
                    continue

                fallback_title = (row.get("Title", "") or "").strip()
                fallback_dt = (row.get("Date", "") or "").strip()

                print(f"[{idx}/{n}] fetch: {url}")

                # default empty record
                rec = {k: "" for k in fieldnames}
                rec["data_source"] = (row.get("data_source", "") or "").strip() or DATA_SOURCE_NAME
                rec["source_url"] = url
                rec["ItemDefaultUrl"] = urlparse(url).path
                rec["Title"] = fallback_title
                rec["PublicationDateAndTime"] = fallback_dt
                rec["FormattedDate"] = iso_to_formatted(fallback_dt)
                rec["sections_json"] = "[]"
                rec["image_urls"] = "[]"
                rec["image_files"] = "[]"

                try:
                    rec2 = parse_detail(session, url, fallback_title=fallback_title, fallback_dt=fallback_dt)
                    rec.update(rec2)

                    image_files = []
                    if DOWNLOAD_IMAGES:
                        try:
                            imgs = json.loads(rec.get("image_urls") or "[]")
                        except Exception as exc:
                            log_failure_event(
                                FAILURE_LOG_JSONL,
                                failure_events,
                                stage="download_image",
                                error=exc,
                                detail_url=url,
                                title=rec.get("Title", "") or fallback_title,
                            )
                            imgs = []

                        for img_url in imgs:
                            local, error_type, error_message = download_image(
                                session,
                                img_url,
                                IMG_DIR,
                            )
                            if local:
                                image_files.append(local)
                            else:
                                log_failure_event(
                                    FAILURE_LOG_JSONL,
                                    failure_events,
                                    stage="download_image",
                                    error_type=error_type or "RuntimeError",
                                    error_message=error_message or "image download failed",
                                    detail_url=url,
                                    title=rec.get("Title", "") or fallback_title,
                                    related_url=img_url,
                                )

                    rec["image_files"] = json.dumps(image_files, ensure_ascii=False)
                    success_count += 1

                except Exception as e:
                    log_failure_event(
                        FAILURE_LOG_JSONL,
                        failure_events,
                        stage="detail_page",
                        error=e,
                        detail_url=url,
                        title=fallback_title,
                    )
                    print(f"[WARN] failed: {url}\n  {e}")

                w.writerow({k: rec.get(k, "") for k in fieldnames})
                fjsonl.write(json.dumps({k: rec.get(k, "") for k in fieldnames}, ensure_ascii=False) + "\n")
                new_records.append({k: rec.get(k, "") for k in fieldnames})
                written_count += 1

                time.sleep(SLEEP_SEC)
    except Exception as exc:
        log_failure_event(
            FAILURE_LOG_JSONL,
            failure_events,
            stage="run",
            error=exc,
        )
        end_status_row = build_status_row(
            status="失败",
            status_message=summarize_failure_events(
                failure_events=failure_events,
                has_input_urls=has_input_urls,
                planned_update_count=planned_update_count,
                success_count=success_count,
            ),
            run_time=pd.Timestamp(datetime.now()),
            update_count=success_count,
            total_count=existing_total_count + written_count,
        )
        write_status_xlsx(end_status_row, STATUS_XLSX)
        raise

    end_status_row = build_status_row(
        status=resolve_final_status(
            has_input_urls=has_input_urls,
            planned_update_count=planned_update_count,
            success_count=success_count,
            failure_count=len(failure_events),
        ),
        status_message=summarize_failure_events(
            failure_events=failure_events,
            has_input_urls=has_input_urls,
            planned_update_count=planned_update_count,
            success_count=success_count,
        ),
        run_time=pd.Timestamp(datetime.now()),
        update_count=success_count,
        total_count=existing_total_count + written_count,
    )
    write_status_xlsx(end_status_row, STATUS_XLSX)
    sync_detail_outputs(out_csv, out_xlsx, DATA_SOURCE_NAME)
    if write_detail_output_xlsx(new_records, new_only_xlsx, DATA_SOURCE_NAME):
        print(f"[DONE] saved: {new_only_xlsx}")

    print(f"[DONE] saved: {out_csv}")
    print(f"[DONE] saved: {out_xlsx}")
    print(f"[DONE] saved: {out_jsonl}")
    print(f"[DONE] failure log : {FAILURE_LOG_JSONL}")
    print(f"[DONE] status xlsx: {STATUS_XLSX}")
    if DOWNLOAD_IMAGES:
        print(f"[DONE] images saved in: {IMG_DIR}")


if __name__ == "__main__":
    main()
