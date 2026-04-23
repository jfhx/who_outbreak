#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Crawl the WHO publications listing for emergency reports.

This script:
- paginates with $top + $skip
- filters by health topic
- writes JSONL + CSV
- builds item page urls from ItemDefaultUrl
- uses DownloadUrl from the API
- only saves unseen links during reruns
"""

import json
import os
import random
import time
from datetime import datetime, timezone
from typing import Dict, List
from urllib.parse import urljoin

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE = "https://www.who.int"
API = "https://www.who.int/api/hubs/meetingreports"

# ===== Config =====
HEALTH_TOPIC_ID = "ad895755-4829-4f0b-9b75-da1a58d57400"  # Emergencies
OUTDIR = "./who_emergencies_docs"
TOP = 100
SLEEP_RANGE = (0.15, 0.6)
MAX_RETRIES = 5
BACKOFF_BASE = 1.5

# Listing API request params.
SF_SITE = "15210d59-ad60-47ff-a542-7ed76645f0c7"
SF_PROVIDER = "OpenAccessProvider"
SF_CULTURE = "en"

SELECT_FIELDS = "Title,ItemDefaultUrl,FormatedDate,Tag,ThumbnailUrl,DownloadUrl,TrimmedTitle"
DATA_SOURCE = "WHO_emergency_news"


def jitter_sleep():
    time.sleep(random.uniform(*SLEEP_RANGE))


def make_session() -> requests.Session:
    session = requests.Session()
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
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/144.0.0.0 Safari/537.36 Edg/144.0.0.0",
        "Accept": "application/json, text/javascript, */*; q=0.01",
        "X-Requested-With": "XMLHttpRequest",
        "Referer": "https://www.who.int/publications/m",
        "Connection": "close",
    })
    return session


def safe_get_json(
    session: requests.Session,
    url: str,
    params: dict,
    timeout=(15, 60),
    max_attempts: int = MAX_RETRIES,
) -> dict:
    last_exc = None

    for attempt in range(1, max_attempts + 1):
        try:
            response = session.get(url, params=params, timeout=timeout)
            if response.status_code >= 400:
                raise requests.HTTPError(
                    f"HTTP {response.status_code} for {response.url}\n{response.text[:1200]}"
                )
            return response.json()
        except (
            requests.exceptions.SSLError,
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
        ) as exc:
            last_exc = exc
            if attempt == max_attempts:
                raise

            wait = BACKOFF_BASE ** attempt + random.uniform(0.1, 0.5)
            print(
                f"[WARN] request failed ({type(exc).__name__}) on attempt "
                f"{attempt}/{max_attempts}, retrying in {wait:.1f}s"
            )
            time.sleep(wait)

    if last_exc is not None:
        raise last_exc
    raise RuntimeError("safe_get_json exited without a response or exception")


def build_filter(health_id: str) -> str:
    return f"healthtopics/any(a:a eq {health_id})"


def build_item_page_url(item_default_url: str) -> str:
    if not item_default_url:
        return ""
    if not item_default_url.startswith("/"):
        item_default_url = "/" + item_default_url
    return urljoin(BASE, "/publications/m/item" + item_default_url)


def normalize_url(url: str) -> str:
    return (url or "").strip()


def load_existing_records(jsonl_path: str, csv_path: str) -> List[Dict]:
    if os.path.exists(jsonl_path):
        records = []
        with open(jsonl_path, "r", encoding="utf-8") as handle:
            for line in handle:
                line = line.strip()
                if not line:
                    continue
                try:
                    records.append(json.loads(line))
                except json.JSONDecodeError:
                    continue
        return records

    if os.path.exists(csv_path):
        dataframe = pd.read_csv(csv_path, dtype=str).fillna("")
        return dataframe.to_dict(orient="records")

    return []


def build_existing_url_set(records: List[Dict]) -> set:
    existing_urls = set()
    for record in records:
        item_page_url = normalize_url(record.get("item_page_url", ""))
        if item_page_url:
            existing_urls.add(item_page_url)
    return existing_urls


def dedupe_records(records: List[Dict]) -> List[Dict]:
    deduped = []
    seen_urls = set()

    for record in records:
        item_page_url = normalize_url(record.get("item_page_url", ""))
        if item_page_url:
            if item_page_url in seen_urls:
                continue
            seen_urls.add(item_page_url)
        deduped.append(record)

    return deduped


def attach_data_source(records: List[Dict]) -> List[Dict]:
    return [{"data_source": DATA_SOURCE, **record} for record in records]


def iter_all(session: requests.Session, existing_urls: set = None):
    skip = 0
    total = None
    filter_expr = build_filter(HEALTH_TOPIC_ID)
    existing_urls = existing_urls or set()

    while True:
        params = {
            "sf_site": SF_SITE,
            "sf_provider": SF_PROVIDER,
            "sf_culture": SF_CULTURE,
            "$orderby": "PublicationDateAndTime desc",
            "$select": SELECT_FIELDS,
            "$format": "json",
            "$top": TOP,
            "$skip": skip,
            "$filter": filter_expr,
            "$count": "true",
        }

        data = safe_get_json(session, API, params=params)

        if total is None:
            total = data.get("@odata.count")
            print(f"[INFO] total = {total}")

        items = data.get("value", [])
        if not items:
            break

        page_new_count = 0
        for item in items:
            item_page_url = build_item_page_url((item.get("ItemDefaultUrl") or "").strip())
            if item_page_url in existing_urls:
                continue
            page_new_count += 1
            yield item

        skip += len(items)
        print(f"[INFO] fetched {skip}/{total}")

        # Results are sorted newest first. If a whole page is already known,
        # later pages are expected to be older known records as well.
        if existing_urls and page_new_count == 0:
            print("[INFO] reached existing records, stop incremental sync")
            break

        if total is not None and skip >= total:
            break

        jitter_sleep()


def main():
    os.makedirs(OUTDIR, exist_ok=True)
    out_jsonl = os.path.join(OUTDIR, "who_docs_emergencies.jsonl")
    out_csv = os.path.join(OUTDIR, "who_docs_emergencies.csv")

    existing_records = load_existing_records(out_jsonl, out_csv)
    existing_urls = build_existing_url_set(existing_records)
    session = make_session()

    new_rows = []
    for index, item in enumerate(iter_all(session, existing_urls=existing_urls), start=1):
        title = (item.get("Title") or "").strip()
        trimmed = (item.get("TrimmedTitle") or "").strip()
        date_str = (item.get("FormatedDate") or "").strip()
        tag = (item.get("Tag") or "").strip()
        thumb = (item.get("ThumbnailUrl") or "").strip()
        download = (item.get("DownloadUrl") or "").strip()
        item_default_url = (item.get("ItemDefaultUrl") or "").strip()

        record = {
            "data_source": DATA_SOURCE,
            "title": title,
            "trimmed_title": trimmed,
            "date": date_str,
            "tag": tag,
            "item_default_url": item_default_url,
            "item_page_url": build_item_page_url(item_default_url),
            "download_url": download,
            "thumbnail_url": thumb,
            "fetched_at_utc": datetime.now(timezone.utc).isoformat(),
        }
        new_rows.append(record)

        if index % 50 == 0:
            print(f"[INFO] processed {index} new records...")

        jitter_sleep()

    all_rows = attach_data_source(dedupe_records(new_rows + existing_records))

    with open(out_jsonl, "w", encoding="utf-8") as handle:
        for record in all_rows:
            handle.write(json.dumps(record, ensure_ascii=False) + "\n")

    dataframe = pd.DataFrame(all_rows)
    dataframe.to_csv(out_csv, index=False, encoding="utf-8-sig")

    print(f"[DONE] JSONL: {out_jsonl}")
    print(f"[DONE] CSV  : {out_csv}")
    print(f"[DONE] existing: {len(existing_records)}")
    print(f"[DONE] new     : {len(new_rows)}")
    print(f"[DONE] total   : {len(dataframe)}")


if __name__ == "__main__":
    main()
