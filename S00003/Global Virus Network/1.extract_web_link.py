import csv
import os
import time
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://gvn.org/",
}

OUTPUT_FILE = "gvn_news_now.csv"
FAILED_PAGES_FILE = "gvn_news_failed_pages_now.csv"
DATA_SOURCE = "GVN_news"


class GVNScraper:
    def __init__(self, max_retries=5, retry_delay=2.0, polite_delay=1.5):
        self.base_url = "https://gvn.org/about/news/"
        self.session = requests.Session()
        self.session.headers.update(HEADERS)
        self.max_retries = max_retries
        self.retry_delay = retry_delay
        self.polite_delay = polite_delay

        self.scraped_urls = set()
        self.existing_news = []
        self.new_records = []
        self.failed_pages = []
        self.latest_saved_url = None

    def _normalize_url(self, url):
        return url.rstrip("/")

    def load_existing_data(self, filename):
        self.scraped_urls = set()
        self.existing_news = []
        self.new_records = []
        self.failed_pages = []
        self.latest_saved_url = None

        if not os.path.exists(filename):
            print("未找到历史结果文件，本次将执行全量抓取。")
            return 0

        try:
            with open(filename, "r", newline="", encoding="utf-8-sig") as file_obj:
                reader = csv.DictReader(file_obj)
                for row in reader:
                    url = (row.get("URL") or "").strip()
                    if not url or url in self.scraped_urls:
                        continue

                    normalized_row = {
                        "data_source": row.get("data_source", DATA_SOURCE),
                        "Title": row.get("Title", ""),
                        "URL": url,
                        "Date": row.get("Date", "N/A"),
                        "Image_URL": row.get("Image_URL", "N/A"),
                        "Summary": row.get("Summary", ""),
                        "Source_Page": row.get("Source_Page", ""),
                    }
                    self.existing_news.append(normalized_row)
                    self.scraped_urls.add(url)

            if self.existing_news:
                self.latest_saved_url = self.existing_news[0]["URL"]
                print(f"已加载 {len(self.existing_news)} 条历史记录，将只补抓新链接。")
            else:
                print("历史结果文件为空，本次将执行全量抓取。")

            return len(self.existing_news)
        except Exception as exc:
            print(f"读取历史结果文件失败，将改为全量抓取。错误信息: {exc}")
            self.scraped_urls = set()
            self.existing_news = []
            self.latest_saved_url = None
            return 0

    def fetch_with_retry(self, url, timeout=20):
        last_error = None

        for attempt in range(1, self.max_retries + 1):
            try:
                response = self.session.get(url, timeout=timeout)
                response.raise_for_status()
                return response, None
            except requests.exceptions.RequestException as exc:
                last_error = exc
                print(
                    f"请求失败，第 {attempt}/{self.max_retries} 次: {url}\n"
                    f"错误信息: {exc}"
                )

                if attempt < self.max_retries:
                    sleep_seconds = self.retry_delay * attempt
                    print(f"等待 {sleep_seconds:.1f} 秒后重试...")
                    time.sleep(sleep_seconds)

        return None, str(last_error)

    def get_page_count(self):
        print("正在检测总页数...")
        response, error = self.fetch_with_retry(self.base_url, timeout=15)
        if response is None:
            print(f"检测页数失败，使用默认 1 页。错误信息: {error}")
            return 1

        soup = BeautifulSoup(response.text, "html.parser")
        pagination = soup.select_one(".wpgb-pagination")
        if not pagination:
            return 1

        page_numbers = []
        for link in pagination.select("a"):
            text = link.get_text(strip=True)
            if text.isdigit():
                page_numbers.append(int(text))

        return max(page_numbers) if page_numbers else 1

    def scrape_page(self, page_num):
        url = f"{self.base_url}?_page={page_num}" if page_num > 1 else self.base_url
        print(f"正在处理: {url}")

        response, error = self.fetch_with_retry(url, timeout=20)
        if response is None:
            return {
                "status": "request_failed",
                "page_num": page_num,
                "url": url,
                "data": [],
                "error": error,
            }

        if page_num > 1 and self._normalize_url(response.url) == self._normalize_url(self.base_url):
            return {
                "status": "page_end",
                "page_num": page_num,
                "url": url,
                "data": [],
                "error": None,
            }

        soup = BeautifulSoup(response.text, "html.parser")
        articles = soup.select(".wpgb-card:not(.wpgb-block-item)")

        page_data = []
        article_urls = []
        for article in articles:
            try:
                title_elem = article.select_one("h3 a")
                if not title_elem:
                    continue

                title = title_elem.get_text(strip=True)
                relative_url = title_elem.get("href", "")
                absolute_url = urljoin(self.base_url, relative_url)
                if not absolute_url:
                    continue

                article_urls.append(absolute_url)
                if absolute_url in self.scraped_urls:
                    continue

                self.scraped_urls.add(absolute_url)

                date_elem = article.select_one("time[datetime]")
                date = date_elem["datetime"] if date_elem else "N/A"

                img_elem = article.select_one("img[data-wpgb-src]") or article.select_one("img[src]")
                if img_elem and "data-wpgb-src" in img_elem.attrs:
                    img_url = img_elem["data-wpgb-src"]
                elif img_elem and "src" in img_elem.attrs:
                    img_url = img_elem["src"]
                else:
                    img_url = "N/A"

                summary_elem = article.select_one("p")
                summary = summary_elem.get_text(strip=True) if summary_elem else ""

                page_data.append(
                    {
                        "data_source": DATA_SOURCE,
                        "Title": title,
                        "URL": absolute_url,
                        "Date": date,
                        "Image_URL": img_url,
                        "Summary": summary,
                        "Source_Page": url,
                    }
                )
            except Exception as exc:
                print(f"解析文章时出错: {exc}")

        return {
            "status": "ok",
            "page_num": page_num,
            "url": url,
            "data": page_data,
            "article_urls": article_urls,
            "error": None,
        }

    def scrape_all(self):
        total_pages = self.get_page_count()
        print(f"检测到总页数: {total_pages}")

        self.failed_pages = []
        self.new_records = []

        successful_pages = 0
        stopped_early = False
        stop_reason = None

        for page_num in range(1, total_pages + 1):
            result = self.scrape_page(page_num)
            status = result["status"]

            if status == "page_end":
                stopped_early = True
                stop_reason = "page_end"
                print(f"第 {page_num} 页被重定向回首页，提前结束抓取。")
                break

            if status == "request_failed":
                self.failed_pages.append(
                    {
                        "Page": result["page_num"],
                        "URL": result["url"],
                        "Error": result["error"] or "Unknown request error",
                    }
                )
                print(f"第 {page_num} 页抓取失败，已记录失败日志，继续后续页面。")
                continue

            page_data = result["data"]
            article_urls = result.get("article_urls", [])
            self.new_records.extend(page_data)
            successful_pages += 1
            print(
                f"已抓取第 {page_num}/{total_pages} 页，"
                f"本页新增 {len(page_data)} 条，累计新增 {len(self.new_records)} 条记录"
            )

            if (
                page_num == 1
                and self.latest_saved_url
                and article_urls
                and article_urls[0] == self.latest_saved_url
                and len(page_data) == 0
            ):
                stopped_early = True
                stop_reason = "up_to_date"
                print("首页最新链接未变化，本次没有新增内容，停止抓取。")
                break

            if self.existing_news and self.new_records and article_urls and len(page_data) == 0:
                stopped_early = True
                stop_reason = "reached_existing"
                print("当前页链接均已存在，已到达历史记录区间，停止抓取。")
                break

            if page_num < total_pages:
                time.sleep(self.polite_delay)

        is_complete = (not stopped_early) and (len(self.failed_pages) == 0)
        merged_data = self.new_records + self.existing_news
        return {
            "data": merged_data,
            "new_count": len(self.new_records),
            "existing_count": len(self.existing_news),
            "total_pages": total_pages,
            "successful_pages": successful_pages,
            "failed_pages": self.failed_pages,
            "complete": is_complete,
            "stopped_early": stopped_early,
            "stop_reason": stop_reason,
        }

    @staticmethod
    def save_to_csv(data, filename):
        if not data:
            print("没有可保存的数据。")
            return False

        fieldnames = ["data_source", "Title", "URL", "Date", "Image_URL", "Summary", "Source_Page"]
        try:
            with open(filename, "w", newline="", encoding="utf-8-sig") as file_obj:
                writer = csv.DictWriter(file_obj, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(data)
            print(f"成功保存 {len(data)} 条记录到 {filename}")
            return True
        except Exception as exc:
            print(f"保存 CSV 时出错: {exc}")
            return False

    @staticmethod
    def save_failed_pages(failed_pages, filename):
        if not failed_pages:
            return False

        fieldnames = ["Page", "URL", "Error"]
        try:
            with open(filename, "w", newline="", encoding="utf-8-sig") as file_obj:
                writer = csv.DictWriter(file_obj, fieldnames=fieldnames)
                writer.writeheader()
                writer.writerows(failed_pages)
            print(f"失败页已保存到 {filename}")
            return True
        except Exception as exc:
            print(f"保存失败页日志时出错: {exc}")
            return False


if __name__ == "__main__":
    scraper = GVNScraper()

    try:
        print("=== GVN新闻抓取开始 ===")
        start_time = time.time()
        scraper.load_existing_data(OUTPUT_FILE)

        result = scraper.scrape_all()

        output_file = OUTPUT_FILE
        scraper.save_to_csv(result["data"], output_file)

        failed_file = None
        if result["failed_pages"]:
            failed_file = FAILED_PAGES_FILE
            scraper.save_failed_pages(result["failed_pages"], failed_file)

        elapsed = time.time() - start_time
        if result["stop_reason"] == "up_to_date":
            status_text = "无需更新"
        elif result["complete"]:
            status_text = "抓取完整完成"
        else:
            status_text = "抓取部分完成"

        print(f"=== {status_text}! 当前总记录 {len(result['data'])} 条 ===")
        print(f"本次新增: {result['new_count']} 条")
        print(f"历史保留: {result['existing_count']} 条")
        print(f"成功页数: {result['successful_pages']}/{result['total_pages']}")
        print(f"失败页数: {len(result['failed_pages'])}")
        if result["stop_reason"] == "page_end":
            print("注意: 分页在预计页数之前结束，请检查网站分页结构是否发生变化。")
        elif result["stop_reason"] == "reached_existing":
            print("已进入历史记录区间，后续旧链接未再重复抓取。")
        print(f"总耗时: {elapsed // 60:.0f}分 {elapsed % 60:.2f}秒")
        print(f"结果已保存到: {output_file}")
        if failed_file:
            print(f"失败页列表已保存到: {failed_file}")
            print("后续可根据失败页列表补抓。")

    except KeyboardInterrupt:
        print("\n用户中断操作，正在保存已抓取数据...")
        output_file = OUTPUT_FILE
        scraper.save_to_csv(scraper.new_records + scraper.existing_news, output_file)

        if scraper.failed_pages:
            failed_file = FAILED_PAGES_FILE
            scraper.save_failed_pages(scraper.failed_pages, failed_file)

        print(f"已抓取数据保存到: {output_file}")
    except Exception as exc:
        print(f"发生未预期错误: {exc}")
