#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Step2: enrich each WHO item page, extract fields, download files + images.

Input: CSV from step1, must contain at least:
- item_page_url
- download_url
Optionally: ItemDefaultUrl / Title / FormatedDate etc.

Output:
- who_docs_emergencies_detail.csv
- who_docs_emergencies_detail.jsonl
- downloads/*
- images/*
- data_collection_status.xlsx
"""

import os
import re
import json
import time
import random
import hashlib
from collections import Counter
from datetime import datetime
from typing import List, Dict, Any, Tuple
from urllib.parse import urljoin, urlparse, urlunparse

import requests
import pandas as pd
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# =========================
# Config
# =========================
INPUT_CSV = r"./who_emergencies_docs/who_docs_emergencies.csv"
OUTDIR = r"./who_emergencies_docs_detail"
DOWNLOAD_DIRNAME = "downloads"
IMG_DIRNAME = "images"
STATUS_XLSX = r"./data_collection_status.xlsx"
FAILURE_LOG_JSONL = os.path.join(OUTDIR, "who_docs_emergencies_failure_log.jsonl")

DATA_SOURCE_NAME = "WHO_emergency_news"
DATA_TYPE_NAME = "\u975e\u7ed3\u6784\u5316"
FETCH_METHOD_NAME = "\u722c\u53d6"
UPDATE_CYCLE_NAME = "\u4e00\u5468"

SLEEP_RANGE = (0.15, 0.5)
TIMEOUT = 60
MAX_IMAGES_PER_PAGE = 200
DOWNLOAD_IMAGES = False   # todo 先不要下载图片
DOWNLOADABLE_EXTENSIONS = (".pdf", ".xlsx", ".xls", ".csv", ".json", ".xml", ".zip")
USE_ENV_PROXY = False     # 是否读取系统代理环境变量走代理
MAX_RETRIES = 3
BACKOFF_BASE = 1.5
# =========================

BASE = "https://www.who.int"


def jitter_sleep():
    time.sleep(random.uniform(*SLEEP_RANGE))


def make_session() -> requests.Session:
    s = requests.Session()
    s.trust_env = USE_ENV_PROXY
    retry = Retry(
        total=MAX_RETRIES,
        connect=MAX_RETRIES,
        read=MAX_RETRIES,
        status=MAX_RETRIES,
        backoff_factor=BACKOFF_BASE,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=1, pool_maxsize=1)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36 Edg/144.0.0.0",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        "Connection": "keep-alive",
    })
    return s


def normalize_url(s: str) -> str:
    if not s:
        return ""
    s = str(s).strip()

    if s.count("https://") <= 1:
        return s

    parts = s.split("https://")
    cands = ["https://" + p for p in parts if p]
    for c in cands:
        if "who.int/publications/m/item/" in c:
            return c.strip()
    return cands[-1].strip()


def ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)


def safe_filename(name: str, fallback: str = "file") -> str:
    name = (name or "").strip()
    if not name:
        name = fallback
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    if len(name) > 180:
        name = name[:180].rstrip()
    return name


def head_text(el) -> str:
    return re.sub(r"\s+", " ", el.get_text(" ", strip=True)) if el else ""


def url_sha1(url: str) -> str:
    return hashlib.sha1(url.encode("utf-8")).hexdigest()[:10]


def clean_url_for_filename(url: str) -> str:
    try:
        parsed = urlparse(url)
        cleaned = parsed._replace(query="", fragment="")
        return urlunparse(cleaned)
    except Exception:
        return url


def guess_extension_from_url(url: str, fallback: str = ".pdf") -> str:
    clean_url = clean_url_for_filename(url)
    ext = os.path.splitext(urlparse(clean_url).path)[1].lower()
    if ext in DOWNLOADABLE_EXTENSIONS:
        return ext
    return fallback


def download_file(session: requests.Session, url: str, out_path: str) -> Tuple[bool, str, str]:
    if not url:
        return False, "ValueError", "empty download url"
    if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
        return True, "", ""

    try:
        r = session.get(url, stream=True, timeout=TIMEOUT)
    except requests.exceptions.RequestException as exc:
        print(f"[WARN] download failed: {url} ({type(exc).__name__})")
        return False, type(exc).__name__, str(exc)
    if r.status_code >= 400:
        print(f"[WARN] download failed: {url} (HTTP {r.status_code})")
        return False, "HTTPError", f"HTTP {r.status_code}"

    try:
        with open(out_path, "wb") as fw:
            for chunk in r.iter_content(chunk_size=1024 * 128):
                if chunk:
                    fw.write(chunk)
    except Exception as exc:
        if os.path.exists(out_path):
            try:
                os.remove(out_path)
            except OSError:
                pass
        print(f"[WARN] write failed: {out_path} ({type(exc).__name__})")
        return False, type(exc).__name__, str(exc)

    if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
        return True, "", ""
    return False, "RuntimeError", "download finished but output file is empty"


def extract_page_title(soup: BeautifulSoup) -> str:
    h1 = soup.find("h1")
    if head_text(h1):
        return head_text(h1)

    og = soup.find("meta", attrs={"property": "og:title"}) or soup.find("meta", attrs={"name": "og:title"})
    if og and og.get("content"):
        return og["content"].strip()

    if soup.title and soup.title.string:
        return soup.title.string.strip()

    return ""


def extract_pub_times(soup: BeautifulSoup) -> Tuple[str, str]:
    iso = ""
    formatted = ""

    for key in ["article:published_time", "og:updated_time", "article:modified_time", "date", "dc.date"]:
        meta = soup.find("meta", attrs={"property": key}) or soup.find("meta", attrs={"name": key})
        if meta and meta.get("content"):
            iso = meta["content"].strip()
            break

    time_el = soup.find("time")
    if time_el:
        if time_el.get("datetime") and not iso:
            iso = time_el["datetime"].strip()
        formatted = head_text(time_el) or formatted

    if not formatted:
        text = soup.get_text("\n", strip=True)
        match = re.search(r"\b(\d{1,2}\s+[A-Za-z]+\s+\d{4})\b", text)
        if match:
            formatted = match.group(1)

    return iso, formatted


def pick_best_content_container(soup: BeautifulSoup) -> BeautifulSoup:
    for css in [
        "div.dynamic-content__description",
        "div.dynamic-content__description-container",
    ]:
        el = soup.select_one(css)
        if el:
            return el

    main = soup.find("main")
    if main:
        return main

    article = soup.find("article")
    if article:
        return article

    for css in [
        "div.sf-content",
        "div.page-content",
        "div#PageContent",
        "div#page-content",
        "div.content",
        "div.article",
        "div.detail",
    ]:
        el = soup.select_one(css)
        if el:
            return el

    return soup.body or soup


def build_sections_json(container: BeautifulSoup) -> List[Dict[str, Any]]:
    sections = []
    current = {"heading": "", "blocks": []}

    def flush():
        nonlocal current
        if current["heading"] or current["blocks"]:
            sections.append(current)
        current = {"heading": "", "blocks": []}

    for el in container.find_all(["h2", "h3", "h4", "p", "li"], recursive=True):
        tag = el.name.lower()
        txt = head_text(el)
        if not txt:
            continue
        if tag in ["p", "li"] and len(txt) <= 1:
            continue

        if tag in ["h2", "h3", "h4"]:
            flush()
            current["heading"] = txt
        else:
            current["blocks"].append({"type": tag, "text": txt})

    flush()
    return sections


def extract_full_text(container: BeautifulSoup) -> str:
    parts = []
    for el in container.find_all(["h1", "h2", "h3", "h4", "p", "li"], recursive=True):
        txt = head_text(el)
        if txt:
            parts.append(txt)

    out = []
    seen = set()
    for text in parts:
        key = text.strip()
        if key and key not in seen:
            seen.add(key)
            out.append(key)

    return "\n".join(out).strip()


def extract_regions_and_emergency_event(soup: BeautifulSoup, container: BeautifulSoup) -> Tuple[str, str]:
    regions = []
    events = []

    for scope in [container, soup]:
        for a in scope.find_all("a", href=True):
            href = (a.get("href") or "").strip()
            txt = head_text(a)
            if not href or not txt:
                continue
            href_lower = href.lower()

            if ("/countries/" in href_lower) or ("/country/" in href_lower) or ("/regions/" in href_lower) or ("/region/" in href_lower):
                regions.append(txt)

            if "/emergencies/" in href_lower and ("event" in href_lower or "emergency" in href_lower or "situation" in href_lower):
                events.append(txt)

        if regions or events:
            break

    regions = list(dict.fromkeys(regions))
    events = list(dict.fromkeys(events))
    return ";".join(regions), ";".join(events)


def collect_image_urls(container: BeautifulSoup, page_url: str) -> List[str]:
    urls = []
    for img in container.find_all("img"):
        src = (img.get("src") or img.get("data-src") or img.get("data-original") or "").strip()
        if not src or src.startswith("data:"):
            continue
        urls.append(urljoin(page_url, src))

    uniq = []
    seen = set()
    for url in urls:
        if url not in seen:
            seen.add(url)
            uniq.append(url)
        if len(uniq) >= MAX_IMAGES_PER_PAGE:
            break
    return uniq


def try_find_download_url(soup: BeautifulSoup, page_url: str) -> str:
    file_links = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href:
            continue
        href_lower = href.lower()
        if any(ext in href_lower for ext in DOWNLOADABLE_EXTENSIONS) or "download=true" in href_lower:
            file_links.append(urljoin(page_url, href))

    for url in file_links:
        if "cdn.who.int" in url:
            return url
    return file_links[0] if file_links else ""


def load_existing_detail_records(csv_path: str) -> Dict[str, Dict[str, Any]]:
    if not os.path.exists(csv_path):
        return {}

    df = pd.read_csv(csv_path, dtype=str).fillna("")
    url_column = "source_url" if "source_url" in df.columns else "detail_url" if "detail_url" in df.columns else ""
    if not url_column:
        return {}

    records = {}
    for rec in df.to_dict(orient="records"):
        detail_url = normalize_url(rec.get(url_column, ""))
        if detail_url:
            rec.pop("source_url", None)
            rec["detail_url"] = detail_url
            records[detail_url] = rec
    return records


def attach_data_source(rec: Dict[str, Any]) -> Dict[str, Any]:
    clean_rec = {key: value for key, value in rec.items() if key != "data_source"}
    return {"data_source": DATA_SOURCE_NAME, **clean_rec}


def has_existing_detail_content(rec: Dict[str, Any]) -> bool:
    return any([
        bool((rec.get("page_title") or "").strip()),
        bool((rec.get("full_text") or "").strip()),
        (rec.get("sections_json") or "").strip() not in ["", "[]"],
        bool((rec.get("image_urls") or "").strip()),
    ])


def format_status_date(dt_value) -> str:
    if dt_value is None or pd.isna(dt_value):
        return ""
    ts = pd.Timestamp(dt_value)
    return f"{ts.year}/{ts.month}/{ts.day} {ts.hour:02d}:{ts.minute:02d}:{ts.second:02d}"


def build_status_row(
    status: str,
    status_message: str,
    run_time,
    update_count: int,
    total_count: int,
) -> Dict[str, Any]:
    return {
        "\u6570\u636e\u6e90": DATA_SOURCE_NAME,
        "\u6570\u636e\u7c7b\u578b": DATA_TYPE_NAME,
        "\u8c03\u53d6\u65b9\u5f0f": FETCH_METHOD_NAME,
        "\u72b6\u6001": status,
        "\u72b6\u6001\u8bf4\u660e": status_message,
        "\u66f4\u65b0\u65f6\u95f4": format_status_date(run_time),
        "\u66f4\u65b0\u91cf": update_count,
        "\u66f4\u65b0\u540e\u603b\u91cf": total_count,
        "\u66f4\u65b0\u5468\u671f": UPDATE_CYCLE_NAME,
    }


def estimate_run_counts(df: pd.DataFrame, existing_records: Dict[str, Dict[str, Any]]) -> Tuple[int, int]:
    total_count = 0
    update_count = 0

    for _, row in df.iterrows():
        detail_url = normalize_url(row.get("item_page_url", ""))
        if not detail_url:
            continue

        total_count += 1
        existing_rec = existing_records.get(detail_url)
        if not (existing_rec and has_existing_detail_content(existing_rec)):
            update_count += 1

    return total_count, update_count


def resolve_final_status(total_count: int, new_count: int, download_failure_count: int) -> str:
    if total_count == 0:
        return "\u65e0\u6570\u636e"
    if download_failure_count == 0:
        return "\u6210\u529f"
    if new_count > 0:
        return "\u90e8\u5206\u6210\u529f"
    return "\u5931\u8d25"


def initialize_failure_log(log_path: str):
    with open(log_path, "w", encoding="utf-8") as fw:
        fw.write("")


def append_jsonl_record(jsonl_path: str, payload: Dict[str, Any]):
    with open(jsonl_path, "a", encoding="utf-8") as fw:
        fw.write(json.dumps(payload, ensure_ascii=False) + "\n")


def log_failure_event(
    log_path: str,
    failure_events: List[Dict[str, Any]],
    stage: str,
    error: Exception = None,
    error_type: str = "",
    error_message: str = "",
    detail_url: str = "",
    download_url: str = "",
    title: str = "",
):
    if error is not None:
        error_type = type(error).__name__
        error_message = str(error)

    payload = {
        "run_time": format_status_date(pd.Timestamp(datetime.now())),
        "level": "ERROR",
        "stage": stage,
        "detail_url": detail_url,
        "download_url": download_url,
        "title": title,
        "error_type": error_type,
        "error_message": error_message,
    }
    failure_events.append(payload)
    append_jsonl_record(log_path, payload)


def log_info_event(
    log_path: str,
    stage: str,
    message: str,
    detail_url: str = "",
    download_url: str = "",
    title: str = "",
):
    payload = {
        "run_time": format_status_date(pd.Timestamp(datetime.now())),
        "level": "INFO",
        "stage": stage,
        "detail_url": detail_url,
        "download_url": download_url,
        "title": title,
        "message": message,
    }
    append_jsonl_record(log_path, payload)


def summarize_failure_events(
    failure_events: List[Dict[str, Any]],
    total_count: int,
    planned_update_count: int,
    new_count: int,
    download_failure_count: int,
) -> str:
    if total_count == 0:
        return "\u8f93\u5165\u6570\u636e\u4e3a\u7a7a"
    if planned_update_count == 0 and not failure_events and download_failure_count == 0:
        return "\u672c\u6b21\u8fd0\u884c\u5b8c\u6210\uff0c\u65e0\u65b0\u589e\u94fe\u63a5"
    if not failure_events and download_failure_count == 0:
        return "\u672c\u6b21\u8fd0\u884c\u5b8c\u6210"

    stage_labels = {
        "detail_page": "\u8be6\u60c5\u9875\u6293\u53d6\u5931\u8d25",
        "download_file": "\u6587\u4ef6\u4e0b\u8f7d\u5931\u8d25",
        "run": "\u4efb\u52a1\u8fd0\u884c\u5931\u8d25",
        "write_output": "\u7ed3\u679c\u5199\u5165\u5931\u8d25",
    }
    stage_counts = Counter(event.get("stage", "") for event in failure_events)
    parts = []

    for stage in ["detail_page", "download_file", "run", "write_output"]:
        count = stage_counts.get(stage, 0)
        if count:
            parts.append(f"{stage_labels[stage]} {count}\u6761")

    if download_failure_count and "download_file" not in stage_counts:
        parts.append(f"\u6587\u4ef6\u4e0b\u8f7d\u5931\u8d25 {download_failure_count}\u6761")

    if not parts:
        if new_count > 0:
            return "\u672c\u6b21\u8fd0\u884c\u5b8c\u6210\uff0c\u90e8\u5206\u8bb0\u5f55\u5df2\u66f4\u65b0"
        return "\u672c\u6b21\u8fd0\u884c\u672a\u6210\u529f"

    first_error = failure_events[0] if failure_events else {}
    error_type = (first_error.get("error_type") or "").strip()
    if error_type:
        parts.append(f"\u9996\u4e2a\u9519\u8bef\u7c7b\u578b\uff1a{error_type}")

    return "\uff1b".join(parts)


def write_status_xlsx(status_row: Dict[str, Any], xlsx_path: str):
    columns = [
        "\u6570\u636e\u6e90",
        "\u6570\u636e\u7c7b\u578b",
        "\u8c03\u53d6\u65b9\u5f0f",
        "\u72b6\u6001",
        "\u72b6\u6001\u8bf4\u660e",
        "\u66f4\u65b0\u65f6\u95f4",
        "\u66f4\u65b0\u91cf",
        "\u66f4\u65b0\u540e\u603b\u91cf",
        "\u66f4\u65b0\u5468\u671f",
    ]

    if os.path.exists(xlsx_path):
        existing_df = pd.read_excel(xlsx_path).fillna("")
        if "\u6700\u8fd1\u66f4\u65b0" in existing_df.columns and "\u66f4\u65b0\u65f6\u95f4" not in existing_df.columns:
            existing_df = existing_df.rename(columns={"\u6700\u8fd1\u66f4\u65b0": "\u66f4\u65b0\u65f6\u95f4"})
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


def prepare_export_df(df_out: pd.DataFrame) -> pd.DataFrame:
    export_df = df_out.copy().fillna("")
    if "detail_url" in export_df.columns and "source_url" not in export_df.columns:
        export_df = export_df.rename(columns={"detail_url": "source_url"})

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
    remaining_columns = [c for c in export_df.columns if c not in ordered_columns]
    selected_columns = [c for c in ordered_columns if c in export_df.columns]
    return export_df[selected_columns + remaining_columns]


def derive_item_default_url(detail_url: str) -> str:
    try:
        parsed = urlparse(detail_url)
        path = parsed.path or ""
        match = re.search(r"/publications/m/item(/.+)$", path)
        if match:
            return match.group(1)
        return path
    except Exception:
        return ""


def main():
    ensure_dir(OUTDIR)
    download_dir = os.path.join(OUTDIR, DOWNLOAD_DIRNAME)
    img_dir = os.path.join(OUTDIR, IMG_DIRNAME)
    ensure_dir(download_dir)
    ensure_dir(img_dir)

    df = pd.read_csv(INPUT_CSV, dtype=str).fillna("")
    if "item_page_url" not in df.columns:
        raise RuntimeError("INPUT_CSV must contain column: item_page_url")
    if "download_url" not in df.columns:
        df["download_url"] = ""

    session = make_session()

    out_rows = []
    out_jsonl = os.path.join(OUTDIR, "who_docs_emergencies_detail.jsonl")
    out_csv = os.path.join(OUTDIR, "who_docs_emergencies_detail.csv")
    out_xlsx = os.path.join(OUTDIR, "who_docs_emergencies_detail.xlsx")
    new_only_xlsx = os.path.join(OUTDIR, "who_docs_emergencies_detail_new_links.xlsx")
    existing_records = load_existing_detail_records(out_csv)
    planned_total_count, planned_update_count = estimate_run_counts(df, existing_records)
    total_count = 0
    new_count = 0
    reused_count = 0
    download_failure_count = 0
    failure_events = []
    new_out_rows = []
    run_started_at = pd.Timestamp(datetime.now())
    initialize_failure_log(FAILURE_LOG_JSONL)

    start_status_row = build_status_row(
        status="\u5f00\u59cb",
        status_message="\u4efb\u52a1\u5df2\u542f\u52a8",
        run_time=run_started_at,
        update_count=planned_update_count,
        total_count=planned_total_count,
    )
    write_status_xlsx(start_status_row, STATUS_XLSX)

    try:
        with open(out_jsonl, "w", encoding="utf-8") as fw:
            for idx, row in df.iterrows():
                detail_url = normalize_url(row.get("item_page_url", ""))
                download_url = normalize_url(row.get("download_url", ""))

                item_default_url = (
                    row.get("item_default_url", "") or row.get("ItemDefaultUrl", "") or derive_item_default_url(detail_url)
                )
                title_from_list = row.get("title", "") or row.get("Title", "")
                formatted_date_from_list = row.get("date", "") or row.get("FormatedDate", "") or row.get("FormattedDate", "")

                if not detail_url:
                    continue

                total_count += 1

                existing_rec = existing_records.get(detail_url)
                if existing_rec and has_existing_detail_content(existing_rec):
                    rec = dict(existing_rec)
                    if not rec.get("Title"):
                        rec["Title"] = title_from_list
                    if not rec.get("ItemDefaultUrl"):
                        rec["ItemDefaultUrl"] = item_default_url
                    if not rec.get("FormattedDate"):
                        rec["FormattedDate"] = formatted_date_from_list
                    rec = attach_data_source(rec)

                    fw.write(json.dumps(rec, ensure_ascii=False) + "\n")
                    out_rows.append(rec)
                    reused_count += 1
                    continue

                try:
                    r = session.get(detail_url, timeout=TIMEOUT)
                    if r.status_code >= 400:
                        raise requests.HTTPError(f"HTTP {r.status_code}")
                    html = r.text
                except Exception as exc:
                    log_failure_event(
                        FAILURE_LOG_JSONL,
                        failure_events,
                        stage="detail_page",
                        error=exc,
                        detail_url=detail_url,
                        download_url=download_url,
                        title=title_from_list,
                    )
                    rec = {
                        "detail_url": detail_url,
                        "ItemDefaultUrl": item_default_url,
                        "Title": title_from_list,
                        "PublicationDateAndTime": "",
                        "FormattedDate": formatted_date_from_list,
                        "regionscountries": "",
                        "EmergencyEvent": "",
                        "page_title": "",
                        "full_text": "",
                        "sections_json": "[]",
                        "image_urls": "",
                        "image_files": "",
                    }
                    rec = attach_data_source(rec)
                    fw.write(json.dumps(rec, ensure_ascii=False) + "\n")
                    out_rows.append(rec)
                    continue

                try:
                    soup = BeautifulSoup(html, "lxml")
                except Exception:
                    soup = BeautifulSoup(html, "html.parser")

                page_title = extract_page_title(soup)
                pub_iso, pub_formatted = extract_pub_times(soup)
                if not pub_formatted:
                    pub_formatted = formatted_date_from_list

                container = pick_best_content_container(soup)
                regionscountries, emergency_event = extract_regions_and_emergency_event(soup, container)
                sections = build_sections_json(container)
                full_text = extract_full_text(container)
                image_urls = collect_image_urls(container, detail_url)

                if not download_url:
                    download_url = try_find_download_url(soup, detail_url)

                if download_url:
                    base_name = safe_filename(
                        title_from_list or page_title,
                        fallback=safe_filename(item_default_url, "document"),
                    )
                    suffix = url_sha1(download_url)
                    file_ext = guess_extension_from_url(download_url)
                    download_name = f"{base_name}__{suffix}{file_ext}"
                    download_path = os.path.join(download_dir, download_name)
                    ok, error_type, error_message = download_file(session, download_url, download_path)
                    if not ok:
                        download_failure_count += 1
                        log_failure_event(
                            FAILURE_LOG_JSONL,
                            failure_events,
                            stage="download_file",
                            error_type=error_type,
                            error_message=error_message,
                            detail_url=detail_url,
                            download_url=download_url,
                            title=title_from_list or page_title,
                        )

                image_files = []
                if DOWNLOAD_IMAGES and image_urls:
                    for image_url in image_urls:
                        clean_url = clean_url_for_filename(image_url)
                        ext = os.path.splitext(urlparse(clean_url).path)[1].lower()
                        if ext not in [".jpg", ".jpeg", ".png", ".webp", ".gif", ".svg"]:
                            ext = ".jpg"
                        img_name = f"img_{idx + 1:05d}_{url_sha1(clean_url)}{ext}"
                        img_path = os.path.join(img_dir, img_name)
                        ok, _, _ = download_file(session, image_url, img_path)
                        if ok:
                            image_files.append(img_name)
                        jitter_sleep()

                rec = {
                    "detail_url": detail_url,
                    "ItemDefaultUrl": item_default_url,
                    "Title": title_from_list or page_title,
                    "PublicationDateAndTime": pub_iso,
                    "FormattedDate": pub_formatted,
                    "regionscountries": regionscountries,
                    "EmergencyEvent": emergency_event,
                    "page_title": page_title,
                    "full_text": full_text,
                    "sections_json": json.dumps(sections, ensure_ascii=False),
                    "image_urls": ";".join(image_urls),
                    "image_files": ";".join(image_files),
                }
                rec = attach_data_source(rec)

                fw.write(json.dumps(rec, ensure_ascii=False) + "\n")
                out_rows.append(rec)
                new_out_rows.append(rec)
                new_count += 1

                if (idx + 1) % 25 == 0:
                    print(f"[INFO] processed {idx + 1}/{len(df)}")

                jitter_sleep()

        out_df = pd.DataFrame(out_rows)
        export_df = prepare_export_df(out_df)
        export_df.to_csv(out_csv, index=False, encoding="utf-8-sig")
        export_df.to_excel(out_xlsx, index=False)
        if new_out_rows:
            new_export_df = prepare_export_df(pd.DataFrame(new_out_rows))
            new_export_df.to_excel(new_only_xlsx, index=False)
        else:
            log_info_event(
                FAILURE_LOG_JSONL,
                stage="new_links",
                message="\u672c\u6b21\u8fd0\u884c\u6ca1\u6709\u65b0\u589e\u94fe\u63a5\uff0c\u4e0d\u751f\u6210\u4ec5\u65b0\u589e\u94fe\u63a5\u7684xlsx\u8868\u683c",
            )
    except Exception as exc:
        log_failure_event(
            FAILURE_LOG_JSONL,
            failure_events,
            stage="run",
            error=exc,
        )
        end_status_row = build_status_row(
            status="\u5931\u8d25",
            status_message=summarize_failure_events(
                failure_events=failure_events,
                total_count=planned_total_count,
                planned_update_count=planned_update_count,
                new_count=new_count,
                download_failure_count=download_failure_count,
            ),
            run_time=pd.Timestamp(datetime.now()),
            update_count=new_count,
            total_count=planned_total_count,
        )
        write_status_xlsx(end_status_row, STATUS_XLSX)
        raise

    end_status = resolve_final_status(total_count, new_count, download_failure_count)
    end_status_row = build_status_row(
        status=end_status,
        status_message=summarize_failure_events(
            failure_events=failure_events,
            total_count=planned_total_count,
            planned_update_count=planned_update_count,
            new_count=new_count,
            download_failure_count=download_failure_count,
        ),
        run_time=pd.Timestamp(datetime.now()),
        update_count=new_count,
        total_count=planned_total_count,
    )
    write_status_xlsx(end_status_row, STATUS_XLSX)

    print(f"[DONE] detail csv : {out_csv}")
    print(f"[DONE] detail xlsx: {out_xlsx}")
    if new_out_rows:
        print(f"[DONE] new-links xlsx: {new_only_xlsx}")
    else:
        print(f"[DONE] skipped new-links xlsx: {new_only_xlsx}")
    print(f"[DONE] detail jsonl: {out_jsonl}")
    print(f"[DONE] failure log : {FAILURE_LOG_JSONL}")
    print(f"[DONE] file dir   : {download_dir}")
    print(f"[DONE] img dir    : {img_dir}")
    print(f"[DONE] status xlsx: {STATUS_XLSX}")
    print(f"[DONE] reused     : {reused_count}")
    print(f"[DONE] new items  : {new_count}")


if __name__ == "__main__":
    main()
