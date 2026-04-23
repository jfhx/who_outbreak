#!/data/homebackup/sunxiuqiang/tools/miniconda3/envs/py39/bin/python3.9
# -*- coding: utf-8 -*-

"""
WHO DON crawler
- Step1: crawl OData list endpoint (paged) -> get all items
- Step2: fetch each item detail HTML -> parse title/date/body (best-effort)
- Output: output/don_list.jsonl, output/don_text.jsonl, output/don_text.csv, output/don_text.xlsx

Notes:
- OData commonly supports $top (<=1000) + $skip pagination.
- If WHO changes pagination semantics, adjust paginate() accordingly.
"""

import json
import os
import time
import random
import re
from pathlib import Path
from urllib.parse import urlencode

import requests
from bs4 import BeautifulSoup
import pandas as pd
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


BASE = "https://www.who.int"

LIST_ENDPOINT = (
    "https://www.who.int/api/emergencies/diseaseoutbreaknews"
)

# 你抓包里的固定参数
DEFAULT_PARAMS = {
    "sf_provider": "dynamicProvider372",
    "sf_culture": "en",
    "$orderby": "PublicationDateAndTime desc",
    "$expand": "EmergencyEvent",
    "$select": ",".join([
        "Title",
        "TitleSuffix",
        "OverrideTitle",
        "UseOverrideTitle",
        "regionscountries",
        "ItemDefaultUrl",
        "FormattedDate",
        "PublicationDateAndTime",
    ]),
    "$format": "json",
    "$count": "true",
}

DETAIL_PREFIX = "https://www.who.int/emergencies/disease-outbreak-news/item"
SOUP_PARSER = None
REQUEST_TIMEOUT = 30
REQUEST_RETRIES = 5
REQUEST_BACKOFF = 1.0
DISABLE_ENV_PROXY = os.getenv("WHO_DISABLE_PROXY", "").strip().lower() in {"1", "true", "yes"}
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = SCRIPT_DIR / "output"
LIST_JSONL = OUTPUT_DIR / "don_list.jsonl"
DETAIL_JSONL = OUTPUT_DIR / "don_text.jsonl"
DETAIL_CSV = OUTPUT_DIR / "don_text.csv"
DETAIL_XLSX = OUTPUT_DIR / "don_text.xlsx"


def make_soup(html: str) -> BeautifulSoup:
    global SOUP_PARSER
    try:
        soup = BeautifulSoup(html, "lxml")
        if SOUP_PARSER != "lxml":
            SOUP_PARSER = "lxml"
            print("[INFO] using parser: lxml")
        return soup
    except Exception:
        soup = BeautifulSoup(html, "html.parser")
        if SOUP_PARSER != "html.parser":
            SOUP_PARSER = "html.parser"
            print("[INFO] parser 'lxml' not available, fallback to 'html.parser'")
        return soup


def make_session() -> requests.Session:
    s = requests.Session()
    if DISABLE_ENV_PROXY:
        s.trust_env = False
        s.proxies.clear()
        print("[INFO] system proxy disabled by WHO_DISABLE_PROXY")

    retry = Retry(
        total=REQUEST_RETRIES,
        connect=REQUEST_RETRIES,
        read=REQUEST_RETRIES,
        backoff_factor=REQUEST_BACKOFF,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "HEAD", "OPTIONS"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    s.mount("https://", adapter)
    s.mount("http://", adapter)

    s.headers.update({
        "User-Agent": "Mozilla/5.0 (compatible; DonCrawler/1.0; +https://www.who.int/)",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en,zh-CN;q=0.8,zh;q=0.7",
        "Connection": "keep-alive",
    })
    return s


def get_json(session: requests.Session, url: str, params: dict, timeout=REQUEST_TIMEOUT) -> dict:
    r = session.get(url, params=params, timeout=timeout)
    if r.status_code >= 400:
        # 打印 WHO 返回的错误信息（非常关键）
        print("[HTTP ERROR]", r.status_code, r.url)
        print(r.text[:1000])
    r.raise_for_status()
    return r.json()


def paginate_all(
    session: requests.Session,
    known_detail_urls: set[str] | None = None,
    top: int = 28,
    sleep_range=(0.2, 0.6),
) -> list[dict]:
    """
    WHO 这个 endpoint 在页面请求里用的是 $top=28。
    你把 top 设到 200 会 400。
    所以这里强制 top<=28，然后用 $skip 翻页。
    """
    top = min(int(top), 28)

    all_items = []
    skip = 0
    total = None

    while True:
        params = dict(DEFAULT_PARAMS)
        params["$top"] = str(top)
        params["$skip"] = str(skip)

        data = get_json(session, LIST_ENDPOINT, params=params)

        if total is None:
            total = data.get("@odata.count")
            print(f"[INFO] total = {total}")

        batch = data.get("value", [])
        if not batch:
            print("[INFO] empty batch, stop")
            break

        if known_detail_urls is not None:
            new_in_batch = 0
            for item in batch:
                item_url = item.get("ItemDefaultUrl", "")
                if item_url and build_detail_url(item_url) not in known_detail_urls:
                    new_in_batch += 1

            if new_in_batch == 0:
                print(f"[INFO] page skip={skip} contains no new links, stop pagination")
                break
            print(f"[INFO] fetched page with {new_in_batch}/{len(batch)} new links")

        all_items.extend(batch)
        skip += len(batch)

        print(f"[INFO] fetched {len(batch)} items, accumulated {len(all_items)}")

        if total is not None and len(all_items) >= int(total):
            break

        time.sleep(random.uniform(*sleep_range))

    return all_items

def get_html(session: requests.Session, url: str, timeout=REQUEST_TIMEOUT) -> str:
    r = session.get(url, timeout=timeout)
    r.raise_for_status()
    return r.text


def build_detail_url(item_default_url: str) -> str:
    # item_default_url like "/2026-DON593"
    slug = item_default_url.strip("/").strip()
    return f"{DETAIL_PREFIX}/{slug}"


def clean_text(s: str) -> str:
    s = re.sub(r"\s+", " ", s or "").strip()
    return s


def ensure_output_dir() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def resolve_input_path(path: str | Path, legacy_name: str | None = None) -> Path:
    file_path = Path(path)
    if file_path.exists():
        return file_path
    if legacy_name:
        legacy_path = SCRIPT_DIR / legacy_name
        if legacy_path.exists():
            return legacy_path
    return file_path


def load_existing_details(path: str | Path = DETAIL_JSONL) -> dict[str, dict]:
    existing = {}
    file_path = resolve_input_path(path, legacy_name="output/don_text.jsonl")
    if not file_path.exists():
        return existing

    with file_path.open("r", encoding="utf-8") as f:
        for line_no, line in enumerate(f, 1):
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except json.JSONDecodeError:
                print(f"[WARN] skip invalid json line: {file_path}#{line_no}")
                continue

            source_url = rec.get("source_url") or rec.get("detail_url")
            if source_url:
                rec["source_url"] = source_url
                rec.pop("detail_url", None)
                existing[source_url] = rec

    return existing


def load_existing_list(path: str | Path = LIST_JSONL) -> dict[str, dict]:
    existing = {}
    file_path = resolve_input_path(path, legacy_name="output/don_list.jsonl")
    if not file_path.exists():
        return existing

    with file_path.open("r", encoding="utf-8") as f:
        for line_no, line in enumerate(f, 1):
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except json.JSONDecodeError:
                print(f"[WARN] skip invalid json line: {file_path}#{line_no}")
                continue

            item_url = rec.get("ItemDefaultUrl")
            if item_url:
                existing[item_url] = rec

    return existing


def merge_records_by_item_url(new_records: list[dict], existing_records: dict[str, dict]) -> list[dict]:
    merged = []
    seen = set()

    for rec in new_records:
        item_url = rec.get("ItemDefaultUrl")
        if not item_url or item_url in seen:
            continue
        merged.append(rec)
        seen.add(item_url)

    for item_url, rec in existing_records.items():
        if item_url in seen:
            continue
        merged.append(rec)
        seen.add(item_url)

    return merged


def write_jsonl(path: str, records: list[dict]) -> None:
    with open(path, "w", encoding="utf-8") as f:
        for rec in records:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")


def parse_don_detail(html: str) -> dict:
    """
    解析详情页：标题、日期、正文（best-effort）
    由于 WHO 页面结构可能改版，这里用多策略兜底。
    示例页面：2026-DON593。:contentReference[oaicite:3]{index=3}
    """
    soup = make_soup(html)

    # 标题：优先 h1
    h1 = soup.find("h1")
    title = clean_text(h1.get_text(" ")) if h1 else ""

    # 日期：页面常出现“30 January 2026”这类，做正则兜底
    text_all = soup.get_text("\n")
    m = re.search(r"\b(\d{1,2}\s+[A-Za-z]+\s+\d{4})\b", text_all)
    date_human = m.group(1) if m else ""

    # 正文：优先 main/article 下的段落
    body_parts = []
    main = soup.find("main")
    if main:
        # 常见正文段落
        for p in main.find_all(["p", "li"], limit=400):
            t = clean_text(p.get_text(" "))
            if t and len(t) >= 20:
                body_parts.append(t)

    # 去重 + 拼接
    seen = set()
    body_uniq = []
    for t in body_parts:
        if t not in seen:
            seen.add(t)
            body_uniq.append(t)

    body = "\n".join(body_uniq).strip()

    return {
        "page_title": title,
        "page_date_human": date_human,
        "body": body,
    }


def main():
    ensure_output_dir()
    session = make_session()
    existing_details = load_existing_details(DETAIL_JSONL)
    existing_list = load_existing_list(LIST_JSONL)
    print(f"[INFO] existing detail cache = {len(existing_details)}")
    print(f"[INFO] existing list cache = {len(existing_list)}")

    # Step1: list
    try:
        fresh_items = paginate_all(session, known_detail_urls=set(existing_details), top=28)
    except requests.exceptions.RequestException as e:
        if not existing_list:
            raise
        print(f"[WARN] list crawl failed, fallback to existing list cache: {e}")
        fresh_items = []
    items = merge_records_by_item_url(fresh_items, existing_list)
    print(f"[DONE] list items = {len(items)} (fresh_scan={len(fresh_items)})")

    # 保存列表（原始 JSONL）
    write_jsonl(LIST_JSONL, items)

    # Step2: detail
    details = []
    new_count = 0
    reused_count = 0
    for i, it in enumerate(items, 1):
        item_url = it.get("ItemDefaultUrl", "")
        if not item_url:
            continue

        url = build_detail_url(item_url)
        if url in existing_details:
            details.append(existing_details[url])
            reused_count += 1
            if i % 25 == 0:
                print(f"[INFO] detail {i}/{len(items)} reused")
            continue

        try:
            html = get_html(session, url)
            parsed = parse_don_detail(html)
            rec = {
                "source_url": url,
                "ItemDefaultUrl": item_url,
                "Title": it.get("Title", ""),
                "PublicationDateAndTime": it.get("PublicationDateAndTime", ""),
                "FormattedDate": it.get("FormattedDate", ""),
                "regionscountries": it.get("regionscountries", []),
                "EmergencyEvent": it.get("EmergencyEvent", None),
                **parsed,
            }
            details.append(rec)
            new_count += 1

            if i % 25 == 0:
                print(f"[INFO] detail {i}/{len(items)} ok")

            time.sleep(random.uniform(0.2, 0.6))

        except requests.HTTPError as e:
            print(f"[WARN] {url} http error: {e}")
        except Exception as e:
            print(f"[WARN] {url} parse error: {e}")

    # 保存详情
    write_jsonl(DETAIL_JSONL, details)

    # CSV（便于你入库/做知识图谱）
    df = pd.DataFrame(details)
    df.insert(0, "data_source", "WHO_outbreak_news")
    if "source_url" in df.columns:
        ordered_columns = ["data_source", "source_url"] + [
            col for col in df.columns if col not in {"data_source", "source_url"}
        ]
        df = df[ordered_columns]
    df.to_csv(DETAIL_CSV, index=False, encoding="utf-8-sig")
    df.to_excel(DETAIL_XLSX, index=False)
    print(
        f"[DONE] detail saved: {len(details)} records "
        f"(new={new_count}, reused={reused_count})"
    )


if __name__ == "__main__":
    main()
