#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import json
import os
import random
import re
import time
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup


# =========================
# Config
# =========================
BASE_DIR = Path(__file__).resolve().parent
INPUT_CSV = BASE_DIR / "output" / "don_text.csv"
INPUT_XLSX = BASE_DIR / "output" / "don_text.xlsx"

OUTPUT_DIR = BASE_DIR / "don_text_extracted_output"
OUT_JSONL = OUTPUT_DIR / "don_text_extracted.jsonl"
OUT_CSV = OUTPUT_DIR / "don_text_extracted.csv"
OUT_XLSX = OUTPUT_DIR / "don_text_extracted.xlsx"
NEW_LINKS_XLSX = OUTPUT_DIR / "don_text_extracted_new_links.xlsx"

DOWNLOAD_IMAGES = True  # 也可以不下载图片 False
IMG_DIR = OUTPUT_DIR / "don_images"

STATUS_XLSX = BASE_DIR / "data_collection_status.xlsx"
FAILURE_LOG_JSONL = OUTPUT_DIR / "don_text_extracted_failure_log.jsonl"

DATA_SOURCE_NAME = "WHO_outbreak_news"
DATA_TYPE_NAME = "非结构化"
FETCH_METHOD_NAME = "爬取"
UPDATE_CYCLE_NAME = "一周"

SLEEP_DETAIL = (0.2, 0.6)
SLEEP_IMG = (0.1, 0.3)
TIMEOUT = 30


# =========================
# Helpers
# =========================
def choose_parser() -> str:
    try:
        import lxml  # noqa: F401

        return "lxml"
    except Exception:
        return "html.parser"


PARSER = choose_parser()


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def normalize_cell(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|]+', "_", name or "")
    name = re.sub(r"\s+", "_", name).strip("_")
    return name[:180] if len(name) > 180 else name


def ensure_parent_dir(path: str) -> None:
    Path(path).parent.mkdir(parents=True, exist_ok=True)


def make_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (compatible; DonCrawler/2.0)",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
            "Accept-Language": "en,zh-CN;q=0.8,zh;q=0.7",
            "Connection": "keep-alive",
            "X-Requested-With": "XMLHttpRequest",
        }
    )
    return session


def get_html(session: requests.Session, url: str) -> str:
    response = session.get(url, timeout=TIMEOUT)
    if response.status_code >= 400:
        print("[HTTP ERROR]", response.status_code, url)
        print(response.text[:1000])
    response.raise_for_status()
    return response.text


def extract_text_preserve_lists(node) -> str:
    lines = []
    for child in node.children:
        if getattr(child, "name", None) is None:
            continue

        if child.name == "p":
            text = clean_text(child.get_text(" "))
            if text:
                lines.append(text)
        elif child.name in ("ul", "ol"):
            for li in child.find_all("li", recursive=False):
                text = clean_text(li.get_text(" "))
                if text:
                    lines.append(f"- {text}")
        else:
            text = clean_text(child.get_text(" "))
            if text:
                lines.append(text)

    text = "\n".join(lines).strip()
    return re.sub(r"\n{3,}", "\n\n", text)


def parse_don_sections(html: str, url: str) -> Dict[str, Any]:
    soup = BeautifulSoup(html, PARSER)

    article = soup.find("article", class_=lambda classes: classes and "sf-detail-body-wrapper" in classes)
    if not article:
        article = soup.find("article")

    h1 = soup.find("h1")
    page_title = clean_text(h1.get_text(" ")) if h1 else ""

    sections: Dict[str, str] = {}
    for h3 in article.find_all("h3", class_="don-section") if article else []:
        section_title = clean_text(h3.get_text(" "))
        content = h3.find_next_sibling("div", class_="don-content")
        if not content:
            continue

        section_text = extract_text_preserve_lists(content)
        if section_text:
            sections[section_title] = section_text

    full_text_parts = [f"## {key}\n{value}" for key, value in sections.items()]
    full_text = "\n\n".join(full_text_parts).strip()

    image_urls = []
    if article:
        for img in article.find_all("img"):
            src = img.get("src") or img.get("data-src")
            if src:
                image_urls.append(urljoin(url, src))

    seen = set()
    unique_image_urls = []
    for image_url in image_urls:
        if image_url not in seen:
            seen.add(image_url)
            unique_image_urls.append(image_url)

    return {
        "page_title": page_title,
        "sections": sections,
        "full_text": full_text,
        "image_urls": unique_image_urls,
    }


def format_status_date(dt_value: Any) -> str:
    if dt_value is None or pd.isna(dt_value):
        return ""

    timestamp = pd.Timestamp(dt_value)
    return (
        f"{timestamp.year}/{timestamp.month}/{timestamp.day} "
        f"{timestamp.hour:02d}:{timestamp.minute:02d}:{timestamp.second:02d}"
    )


def build_status_row(
    status: str,
    status_message: str,
    run_time: Any,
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


def write_status_xlsx(status_row: Dict[str, Any], xlsx_path: str) -> None:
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


def initialize_failure_log(log_path: str) -> None:
    with open(log_path, "w", encoding="utf-8") as file_obj:
        file_obj.write("")


def append_jsonl_record(jsonl_path: str, payload: Dict[str, Any]) -> None:
    with open(jsonl_path, "a", encoding="utf-8") as file_obj:
        file_obj.write(json.dumps(payload, ensure_ascii=False) + "\n")


def log_failure_event(
    log_path: str,
    failure_events: List[Dict[str, Any]],
    stage: str,
    detail_url: str = "",
    title: str = "",
    related_url: str = "",
    refresh_reason: str = "",
    error: Optional[Exception] = None,
    error_type: str = "",
    error_message: str = "",
) -> None:
    if error is not None:
        error_type = type(error).__name__
        error_message = str(error)

    payload = {
        "run_time": format_status_date(pd.Timestamp(datetime.now())),
        "level": "ERROR",
        "stage": stage,
        "detail_url": detail_url,
        "title": title,
        "related_url": related_url,
        "refresh_reason": refresh_reason,
        "error_type": error_type,
        "error_message": error_message,
    }
    failure_events.append(payload)
    append_jsonl_record(log_path, payload)


def log_info_event(
    log_path: str,
    stage: str,
    message: str,
) -> None:
    payload = {
        "run_time": format_status_date(pd.Timestamp(datetime.now())),
        "level": "INFO",
        "stage": stage,
        "detail_url": "",
        "title": "",
        "related_url": "",
        "refresh_reason": "",
        "error_type": "",
        "error_message": message,
    }
    append_jsonl_record(log_path, payload)


def summarize_failure_events(
    failure_events: List[Dict[str, Any]],
    total_count: int,
    refreshed_count: int,
) -> str:
    if total_count == 0:
        return "输入数据为空"
    if not failure_events:
        return "本次运行完成"

    stage_labels = {
        "detail_page": "详情页抓取失败",
        "image_download": "图片下载失败",
        "write_output": "结果写入失败",
        "run": "任务运行失败",
    }
    stage_counts = Counter(event.get("stage", "") for event in failure_events)
    parts = []

    for stage in ["detail_page", "image_download", "write_output", "run"]:
        count = stage_counts.get(stage, 0)
        if count:
            parts.append(f"{stage_labels[stage]} {count}条")

    if refreshed_count > 0:
        parts.append(f"已更新 {refreshed_count}条")

    first_error = failure_events[0] if failure_events else {}
    error_type = clean_text(first_error.get("error_type", ""))
    if error_type:
        parts.append(f"首个错误类型：{error_type}")

    return "；".join(parts) if parts else "本次运行未成功"


def download_images(
    session: requests.Session,
    image_urls: List[str],
    out_dir: Path,
    log_path: str,
    failure_events: List[Dict[str, Any]],
    detail_url: str,
    title: str,
) -> List[str]:
    out_dir.mkdir(parents=True, exist_ok=True)
    saved = []

    for idx, url in enumerate(image_urls, 1):
        try:
            response = session.get(url, stream=True, timeout=TIMEOUT)
            response.raise_for_status()

            path = urlparse(url).path
            filename = os.path.basename(path) or f"img_{idx}.bin"
            filename = safe_filename(filename)

            if "." not in filename:
                content_type = (response.headers.get("Content-Type") or "").lower()
                if "jpeg" in content_type:
                    filename += ".jpg"
                elif "png" in content_type:
                    filename += ".png"
                elif "webp" in content_type:
                    filename += ".webp"
                else:
                    filename += ".bin"

            file_path = out_dir / filename
            if file_path.exists():
                saved.append(str(file_path))
                continue

            with open(file_path, "wb") as file_obj:
                for chunk in response.iter_content(chunk_size=1024 * 64):
                    if chunk:
                        file_obj.write(chunk)

            saved.append(str(file_path))
            time.sleep(random.uniform(*SLEEP_IMG))
        except Exception as exc:
            print(f"[WARN] image download failed: {url} -> {exc}")
            log_failure_event(
                log_path=log_path,
                failure_events=failure_events,
                stage="image_download",
                detail_url=detail_url,
                title=title,
                related_url=url,
                error=exc,
            )

    return saved


def load_input_dataframe() -> pd.DataFrame:
    if INPUT_CSV.exists():
        return pd.read_csv(INPUT_CSV)
    if INPUT_XLSX.exists():
        return pd.read_excel(INPUT_XLSX)
    raise FileNotFoundError(f"未找到输入文件：{INPUT_CSV} 或 {INPUT_XLSX}")


def normalize_extracted_record(record: Dict[str, Any]) -> Dict[str, Any]:
    normalized = dict(record)
    source_url = clean_text(normalized.get("source_url", "") or normalized.get("detail_url", ""))
    if source_url:
        normalized["source_url"] = source_url
    normalized.pop("detail_url", None)
    return normalized


def get_input_source_url(row: pd.Series) -> str:
    return normalize_cell(row.get("source_url", row.get("detail_url", "")))


def load_existing_extracted(path: str) -> Dict[str, Dict[str, Any]]:
    existing: Dict[str, Dict[str, Any]] = {}
    file_path = Path(path)
    if not file_path.exists():
        return existing

    with file_path.open("r", encoding="utf-8") as file_obj:
        for line_no, line in enumerate(file_obj, 1):
            line = line.strip()
            if not line:
                continue

            try:
                record = json.loads(line)
            except json.JSONDecodeError:
                print(f"[WARN] skip invalid json line: {file_path}#{line_no}")
                continue

            normalized = normalize_extracted_record(record)
            source_url = clean_text(normalized.get("source_url", ""))
            if source_url:
                existing[source_url] = normalized

    return existing


def build_source_meta(row: pd.Series) -> Dict[str, str]:
    return {
        "source_url": get_input_source_url(row),
        "ItemDefaultUrl": normalize_cell(row.get("ItemDefaultUrl", "")),
        "Title": normalize_cell(row.get("Title", "")),
        "PublicationDateAndTime": normalize_cell(row.get("PublicationDateAndTime", "")),
        "FormattedDate": normalize_cell(row.get("FormattedDate", "")),
        "regionscountries": normalize_cell(row.get("regionscountries", "")),
        "EmergencyEvent": normalize_cell(row.get("EmergencyEvent", "")),
    }


def should_refresh(row: pd.Series, cached: Optional[Dict[str, Any]]) -> Tuple[bool, str]:
    if not cached:
        return True, "new_url"

    current = build_source_meta(row)
    if not clean_text(cached.get("full_text", "")):
        return True, "missing_full_text"
    if not clean_text(cached.get("sections_json", "")):
        return True, "missing_sections"

    for key, value in current.items():
        if normalize_cell(cached.get(key, "")) != value:
            return True, f"{key}_changed"

    return False, "cached"


def estimate_run_counts(df: pd.DataFrame, existing_records: Dict[str, Dict[str, Any]]) -> Tuple[int, int, int]:
    total_count = 0
    refresh_count = 0
    new_link_count = 0

    for _, row in df.iterrows():
        source_url = get_input_source_url(row)
        if not source_url:
            continue

        total_count += 1
        cached = existing_records.get(source_url)
        if not cached:
            new_link_count += 1
        refresh, _ = should_refresh(row, cached)
        if refresh:
            refresh_count += 1

    return total_count, refresh_count, new_link_count


def resolve_final_status(total_count: int, success_count: int, failure_count: int) -> str:
    if total_count == 0:
        return "无数据"
    if failure_count == 0:
        return "成功"
    if success_count > 0:
        return "部分成功"
    return "失败"


def write_jsonl(path: str, records: List[Dict[str, Any]]) -> None:
    with open(path, "w", encoding="utf-8") as file_obj:
        for record in records:
            file_obj.write(json.dumps(record, ensure_ascii=False) + "\n")


# =========================
# Main
# =========================
def main() -> None:
    df = load_input_dataframe()
    if "source_url" not in df.columns and "detail_url" not in df.columns:
        raise RuntimeError("CSV 中找不到 source_url 列，请确认上一步输出字段。")

    ensure_parent_dir(OUT_JSONL)
    ensure_parent_dir(OUT_CSV)
    ensure_parent_dir(OUT_XLSX)
    ensure_parent_dir(NEW_LINKS_XLSX)
    ensure_parent_dir(STATUS_XLSX)
    ensure_parent_dir(FAILURE_LOG_JSONL)
    Path(IMG_DIR).mkdir(parents=True, exist_ok=True)

    session = make_session()
    existing_records = load_existing_extracted(OUT_JSONL)
    planned_total_count, planned_refresh_count, planned_new_link_count = estimate_run_counts(df, existing_records)
    print(f"[INFO] existing extracted cache = {len(existing_records)}")
    print(f"[INFO] planned new links = {planned_new_link_count}")

    failure_events: List[Dict[str, Any]] = []
    initialize_failure_log(FAILURE_LOG_JSONL)
    if planned_new_link_count == 0:
        log_info_event(
            log_path=FAILURE_LOG_JSONL,
            stage="new_links",
            message="本次运行没有新增链接，不生成仅新增链接内容的xlsx表格",
        )

    run_started_at = pd.Timestamp(datetime.now())
    start_status_row = build_status_row(
        status="开始",
        status_message="任务已启动",
        run_time=run_started_at,
        update_count=planned_refresh_count,
        total_count=planned_total_count,
    )
    write_status_xlsx(start_status_row, STATUS_XLSX)

    out_records: List[Dict[str, Any]] = []
    new_link_records: List[Dict[str, Any]] = []
    new_count = 0
    updated_count = 0
    reused_count = 0

    try:
        for i, row in df.iterrows():
            source_meta = build_source_meta(row)
            url = source_meta["source_url"]
            if not url:
                continue

            cached = existing_records.get(url)
            refresh, reason = should_refresh(row, cached)
            if not refresh:
                out_records.append(cached)
                reused_count += 1
                if ((i + 1) % 20) == 0:
                    print(
                        f"[INFO] scanned {i + 1}/{len(df)} rows, "
                        f"reused={reused_count}, refreshed={new_count + updated_count}"
                    )
                continue

            try:
                html = get_html(session, url)
                parsed = parse_don_sections(html, url)

                item_default_url = source_meta["ItemDefaultUrl"]
                slug = item_default_url.strip("/").strip() if item_default_url else f"row_{i}"

                image_files = []
                if DOWNLOAD_IMAGES and parsed["image_urls"]:
                    image_files = download_images(
                        session=session,
                        image_urls=parsed["image_urls"],
                        out_dir=Path(IMG_DIR) / slug,
                        log_path=FAILURE_LOG_JSONL,
                        failure_events=failure_events,
                        detail_url=url,
                        title=source_meta["Title"] or parsed["page_title"],
                    )

                rec = {
                    **source_meta,
                    "page_title": parsed["page_title"],
                    "full_text": parsed["full_text"],
                    "sections_json": json.dumps(parsed["sections"], ensure_ascii=False),
                    "image_urls": json.dumps(parsed["image_urls"], ensure_ascii=False),
                    "image_files": json.dumps(image_files, ensure_ascii=False),
                }

                out_records.append(rec)
                if cached:
                    updated_count += 1
                else:
                    new_count += 1
                    new_link_records.append(rec)

                if (len(out_records) % 20) == 0:
                    print(
                        f"[INFO] processed {len(out_records)} rows, "
                        f"new={new_count}, updated={updated_count}, reused={reused_count}, "
                        f"last_reason={reason}, last_sections={len(parsed['sections'])}, "
                        f"text_len={len(parsed['full_text'])}"
                    )

                time.sleep(random.uniform(*SLEEP_DETAIL))
            except Exception as exc:
                log_failure_event(
                    log_path=FAILURE_LOG_JSONL,
                    failure_events=failure_events,
                    stage="detail_page",
                    detail_url=url,
                    title=source_meta["Title"],
                    refresh_reason=reason,
                    error=exc,
                )
                if cached:
                    out_records.append(cached)
                    reused_count += 1
                    print(f"[WARN] failed but kept cached record: {url} ({reason}) -> {exc}")
                else:
                    print(f"[WARN] failed: {url} -> {exc}")

        try:
            write_jsonl(OUT_JSONL, out_records)
            out_df = pd.DataFrame(out_records)
            out_df.insert(0, "data_source", DATA_SOURCE_NAME)
            out_df.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")
            out_df.to_excel(OUT_XLSX, index=False)
            if new_link_records:
                new_link_df = pd.DataFrame(new_link_records)
                new_link_df.insert(0, "data_source", DATA_SOURCE_NAME)
                new_link_df.to_excel(NEW_LINKS_XLSX, index=False)
            elif planned_new_link_count > 0:
                log_info_event(
                    log_path=FAILURE_LOG_JSONL,
                    stage="new_links",
                    message=(
                        f"本次运行检测到 {planned_new_link_count} 条新增链接，"
                        "但没有成功抓取到新增链接内容，不生成仅新增链接内容的xlsx表格"
                    ),
                )
        except Exception as exc:
            log_failure_event(
                log_path=FAILURE_LOG_JSONL,
                failure_events=failure_events,
                stage="write_output",
                error=exc,
            )
            raise

        end_status = resolve_final_status(
            total_count=planned_total_count,
            success_count=len(out_records),
            failure_count=len(failure_events),
        )
        end_status_row = build_status_row(
            status=end_status,
            status_message=summarize_failure_events(
                failure_events=failure_events,
                total_count=planned_total_count,
                refreshed_count=new_count + updated_count,
            ),
            run_time=pd.Timestamp(datetime.now()),
            update_count=new_count + updated_count,
            total_count=len(out_records),
        )
        write_status_xlsx(end_status_row, STATUS_XLSX)

        print(f"[DONE] saved jsonl: {OUT_JSONL}")
        print(f"[DONE] saved csv:  {OUT_CSV}")
        print(f"[DONE] saved xlsx: {OUT_XLSX}")
        if new_link_records:
            print(f"[DONE] saved new-links xlsx: {NEW_LINKS_XLSX}")
        else:
            print(f"[DONE] skipped new-links xlsx: {NEW_LINKS_XLSX}")
        print(f"[DONE] failure log: {FAILURE_LOG_JSONL}")
        print(f"[DONE] status xlsx: {STATUS_XLSX}")
        print(
            f"[DONE] records: {len(out_records)} "
            f"(new={new_count}, updated={updated_count}, reused={reused_count})"
        )

    except Exception as exc:
        if not failure_events or failure_events[-1].get("stage") != "run":
            log_failure_event(
                log_path=FAILURE_LOG_JSONL,
                failure_events=failure_events,
                stage="run",
                error=exc,
            )

        end_status_row = build_status_row(
            status=resolve_final_status(
                total_count=planned_total_count,
                success_count=len(out_records),
                failure_count=len(failure_events),
            ),
            status_message=summarize_failure_events(
                failure_events=failure_events,
                total_count=planned_total_count,
                refreshed_count=new_count + updated_count,
            ),
            run_time=pd.Timestamp(datetime.now()),
            update_count=new_count + updated_count,
            total_count=len(out_records),
        )
        write_status_xlsx(end_status_row, STATUS_XLSX)
        raise


if __name__ == "__main__":
    main()
