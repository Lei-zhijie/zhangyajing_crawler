import random
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import quote, urljoin

import pandas as pd
import requests
from lxml import etree
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from config import BASE_DOMAIN, MODULE_MAP, SPIDER_CONFIG, USER_AGENTS


@dataclass
class ArticleRecord:
    article_time: str
    title: str
    content: str
    url: str


def build_session() -> requests.Session:
    session = requests.Session()
    retry = Retry(
        total=5,
        backoff_factor=2,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}),
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def normalize_text(parts: Iterable[str]) -> str:
    text = "".join(parts).replace("\u3000", " ")
    return re.sub(r"\s+", " ", text).strip()


def clean_trs_editor_code(text: str) -> str:
    if not text:
        return text
    cleaned = re.sub(
        r"(?:\.?\s*TRS_Editor\s*(?:P|DIV|TD|TH|SPAN|FONT|UL|LI|A)\{\}\s*)+",
        " ",
        text,
        flags=re.IGNORECASE,
    )
    cleaned = re.sub(r"\.TRS_Editor.*?\}", " ", cleaned, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", cleaned).strip()


def first_non_empty(tree: etree._Element, xpaths: list[str]) -> list[str]:
    for xp in xpaths:
        parts = tree.xpath(xp)
        if parts:
            return parts
    return []


def parse_article(html: str, url: str, config: dict[str, Any]) -> ArticleRecord:
    tree = etree.HTML(html)
    if tree is None:
        return ArticleRecord("", "", "", url)

    title = normalize_text(first_non_empty(tree, config["title_xpaths"]))
    article_time = normalize_text(first_non_empty(tree, config["time_xpaths"]))
    content = clean_trs_editor_code(normalize_text(first_non_empty(tree, config["content_xpaths"])))

    if title and content and not content.startswith(title):
        content = f"{title} {content}"
    return ArticleRecord(article_time, title, content, url)


def load_existing_data(output_path: Path) -> tuple[pd.DataFrame, set[str]]:
    df_existing = pd.DataFrame()
    historical_urls: set[str] = set()
    if not output_path.exists():
        return df_existing, historical_urls

    try:
        df_existing = pd.read_excel(output_path)
        if "url" in df_existing.columns:
            historical_urls = set(df_existing["url"].dropna().tolist())
    except Exception:
        pass
    return df_existing, historical_urls


def prewarm_keyword_session(session: requests.Session, section_name: str, keyword_sections: set[str]) -> None:
    if section_name not in keyword_sections:
        return
    print(f"💡 正在预热访问【{section_name}】搜索主页，获取专属 Cookie...")
    try:
        session.get(
            f"{BASE_DOMAIN}/article/search.html?keyword={quote(section_name)}",
            headers={"User-Agent": random.choice(USER_AGENTS)},
            timeout=10,
        )
    except Exception:
        pass


def build_page_url(api_url: str, pagination_mode: str, cursor: int, last_time: int = 0) -> str:
    separator = "&" if "?" in api_url else "?"
    if pagination_mode == "page_time":
        return f"{api_url}{separator}page_time={cursor}&last_time={last_time}"
    if pagination_mode == "page_time_only":
        return f"{api_url}{separator}page_time={cursor}"
    return f"{api_url}{separator}{pagination_mode}={cursor}"


def build_api_headers(section_name: str, keyword_sections: set[str]) -> dict[str, str]:
    referer_url = BASE_DOMAIN
    if section_name in keyword_sections:
        referer_url = f"{BASE_DOMAIN}/article/search.html?keyword={quote(section_name)}"
    return {
        "User-Agent": random.choice(USER_AGENTS),
        "X-Requested-With": "XMLHttpRequest",
        "Referer": referer_url,
        "Connection": "close",
    }


def unwrap_data_payload(data_payload: Any) -> Any:
    if not isinstance(data_payload, dict):
        return data_payload
    if isinstance(data_payload.get("data"), (str, list, dict)):
        return unwrap_data_payload(data_payload["data"])
    if isinstance(data_payload.get("html"), str):
        return data_payload["html"]
    if isinstance(data_payload.get("list"), list):
        return data_payload["list"]
    if isinstance(data_payload.get("rows"), list):
        return data_payload["rows"]
    if isinstance(data_payload.get("items"), list):
        return data_payload["items"]
    return data_payload


def extract_data_list(data_payload: Any, is_html_list: bool, list_link_xpaths: list[str]) -> list[dict[str, Any]]:
    if isinstance(data_payload, list):
        return data_payload

    if not (is_html_list and isinstance(data_payload, str)):
        return []

    tree = etree.HTML(data_payload)
    if tree is None:
        return []

    seen_urls: set[str] = set()
    anchors: list[Any] = []
    for xp in list_link_xpaths:
        nodes = tree.xpath(xp)
        if nodes:
            anchors.extend(nodes)

    data_list: list[dict[str, Any]] = []
    for a in anchors:
        if not hasattr(a, "get"):
            continue
        url = a.get("href")
        if not url or url in seen_urls:
            continue
        seen_urls.add(url)
        list_title = "".join(a.xpath(".//text()")).strip() or a.get("title", "").strip()
        data_list.append({"url": url, "title": list_title or "未知标题", "time": None})
    return data_list


def fetch_detail_task(
    item: dict[str, Any],
    session: requests.Session,
    config: dict[str, Any],
    run_seen_urls: set[str],
    historical_urls: set[str],
    state_lock: threading.Lock,
) -> dict[str, Any]:
    article_url = urljoin(BASE_DOMAIN, item.get("url", ""))

    if "/article/detail/" not in article_url:
        return {"status": "skip", "reason": "非详情页", "url": article_url}

    with state_lock:
        if article_url in run_seen_urls:
            return {
                "status": "skip",
                "reason": "本次运行重复",
                "url": article_url,
                "title": item.get("title", "未知"),
            }

    if article_url in historical_urls:
        return {"status": "stop", "title": item.get("title", "未知标题")}

    try:
        time.sleep(random.uniform(0.1, 1.2))
        detail_headers = {"User-Agent": random.choice(USER_AGENTS), "Connection": "close"}
        detail_resp = session.get(article_url, headers=detail_headers, timeout=15)
        detail_resp.encoding = "utf-8"
        detail_resp.raise_for_status()

        record = parse_article(detail_resp.text, article_url, config)
        if not record.title and item.get("title") and item.get("title") != "未知标题":
            record.title = re.sub(r"\s+", " ", item.get("title")).strip()
        if not record.article_time and item.get("time"):
            record.article_time = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(item["time"] / 1000))

        if "证券时报官方网站" in record.title or len(record.content) < 10:
            return {"status": "skip", "reason": "非新闻脏数据", "url": article_url}
        return {"status": "success", "record": record}
    except Exception as de:
        return {"status": "error", "url": article_url, "error": de}


def process_page_items(
    data_list: list[dict[str, Any]],
    session: requests.Session,
    config: dict[str, Any],
    run_seen_urls: set[str],
    historical_urls: set[str],
    new_records: list[ArticleRecord],
) -> tuple[bool, int]:
    stop_crawling = False
    page_duplicate_count = 0
    print_lock = threading.Lock()
    state_lock = threading.Lock()

    with ThreadPoolExecutor(max_workers=8) as executor:
        futures = [
            executor.submit(fetch_detail_task, item, session, config, run_seen_urls, historical_urls, state_lock)
            for item in data_list
        ]

        for future in as_completed(futures):
            result = future.result()
            status = result["status"]

            with print_lock:
                if status == "stop":
                    print(f"🛑 遇到历史数据：{result['title'][:15]}... 触发增量保护，准备停止。")
                    stop_crawling = True
                    continue
                if status == "skip":
                    title = result.get("title", "未知")[:15]
                    print(f"  ⏭️ 跳过 ({result['reason']}): {title}... ({result['url']})")
                    if result["reason"] == "本次运行重复":
                        page_duplicate_count += 1
                    continue
                if status == "error":
                    print(f"  ❌ 抓取详情失败 ({result['url']}): {result['error']}")
                    continue

            record = result["record"]
            with state_lock:
                if record.url in run_seen_urls:
                    page_duplicate_count += 1
                    continue
                run_seen_urls.add(record.url)
                new_records.append(record)

            display_title = record.title[:30] + "..." if len(record.title) > 30 else record.title
            with print_lock:
                print(f"  📥 抓取成功: {display_title if display_title else '未提取到标题'}")

    return stop_crawling, page_duplicate_count


def crawl_section(section_name: str, max_pages: int) -> None:
    config = SPIDER_CONFIG[section_name]
    api_url = config["api_url"]
    output_path = config["output_path"]
    is_html_list = config["is_html_list"]
    pagination_mode = config.get("pagination_mode", "page_time" if is_html_list else "page")
    list_link_xpaths = config.get("list_link_xpaths", ['//a[contains(@href, "/article/detail/")]', '//a[contains(@href, "/article/")]'])

    print(f"\n--- 开始检查【{section_name}】更新 ---")

    df_existing, historical_urls = load_existing_data(output_path)
    keyword_sections = set(MODULE_MAP.get("关键词", []))
    session = build_session()
    prewarm_keyword_session(session, section_name, keyword_sections)

    new_records: list[ArticleRecord] = []
    run_seen_urls: set[str] = set()
    consecutive_errors = 0
    empty_pages_count = 0
    current_page_cursor = 1
    stop_crawling = False

    for page_num in range(1, max_pages + 1):
        if stop_crawling or consecutive_errors >= 3:
            break

        current_api_url = build_page_url(api_url, pagination_mode, current_page_cursor, config.get("last_time", 0))
        api_headers = build_api_headers(section_name, keyword_sections)

        try:
            resp = session.get(current_api_url, headers=api_headers, timeout=15)
            resp.encoding = "utf-8"
            resp.raise_for_status()

            json_resp = resp.json()
            next_cursor = json_resp.get("page_time")
            data_payload = unwrap_data_payload(json_resp.get("data", []))
            data_list = extract_data_list(data_payload, is_html_list, list_link_xpaths)

            if not data_list:
                empty_pages_count += 1
                if section_name in keyword_sections:
                    print(f"【终极诊断】实际请求的URL: {current_api_url}")
                    print(f"【终极诊断】服务器完整返回: {json_resp}")
                if empty_pages_count <= 3:
                    print(f"\n⚠️ 第 {current_page_cursor} 页为空。触发【空页穿透机制】，尝试跳过... ({empty_pages_count}/3)")
                    current_page_cursor = next_cursor if next_cursor else current_page_cursor + 1
                    continue
                print(f"\n⚠️ 连续 {empty_pages_count} 页没有获取到数据，已彻底到达尽头，【{section_name}】抓取结束。")
                break

            empty_pages_count = 0
            consecutive_errors = 0
            print(f"\n📄 正在抓取游标第 {current_page_cursor} 页，本页共发现 {len(data_list)} 条新闻...")

            stop_from_page, page_duplicate_count = process_page_items(
                data_list=data_list,
                session=session,
                config=config,
                run_seen_urls=run_seen_urls,
                historical_urls=historical_urls,
                new_records=new_records,
            )
            if stop_from_page:
                stop_crawling = True

            if page_duplicate_count >= len(data_list) and len(data_list) > 0:
                print(f"\n⚠️ 严重警告：第 {page_num} 页的数据与上一页完全重复！")
                print("💡 服务器可能不支持继续翻页，触发防死循环熔断，安全结束本频道抓取。")
                break

            current_page_cursor = next_cursor if next_cursor else current_page_cursor + 1

            if not stop_crawling:
                time.sleep(random.uniform(5, 8))
            if not stop_crawling and page_num % 10 == 0:
                sleep_time = random.uniform(15, 25)
                print(f"\n☕ 已连续抓取 {page_num} 页，触发高级防护机制，深度休眠 {sleep_time:.1f} 秒...")
                time.sleep(sleep_time)
        except Exception as e:
            print(f"抓取第 {page_num} 页失败: {e}")
            consecutive_errors += 1

    if new_records:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        df_new = pd.DataFrame([{"time": r.article_time, "title": r.title, "content": r.content, "url": r.url} for r in new_records])
        df_final = pd.concat([df_new, df_existing], ignore_index=True) if not df_existing.empty else df_new
        df_final.to_excel(output_path, index=False)
        print(f"\n✅ 【{section_name}】运行完毕！本次新增 {len(df_new)} 条，总计: {len(df_final)} 条")
    else:
        print(f"\n✅ 【{section_name}】无新数据更新。总计: {len(df_existing) if not df_existing.empty else 0} 条")


def run_spider(module_name: str, max_pages: int = 10) -> None:
    if module_name.upper() == "ALL":
        sections: list[str] = []
        for s_list in MODULE_MAP.values():
            sections.extend(s_list)
        display_name = "全部模块 (ALL)"
    elif module_name in MODULE_MAP:
        sections = MODULE_MAP[module_name]
        display_name = module_name
    else:
        print(f"[!] 错误：未知的模块 '{module_name}'。当前支持的模块有: {list(MODULE_MAP.keys())} 以及 'ALL'")
        return

    print("=" * 60)
    print(f"🚀 启动集群抓取模块：【{display_name}】 (下辖共 {len(sections)} 个子频道)")
    print("=" * 60)

    for idx, section in enumerate(sections):
        crawl_section(section, max_pages)
        if idx < len(sections) - 1:
            print("\n💤 频道切换中，深度休眠 8 秒保护服务器连接池...")
            time.sleep(8)

    print("\n🎉 任务执行完毕，数据已全自动入库！")


if __name__ == "__main__":
    TARGET_MODULE = "ALL"
    run_spider(TARGET_MODULE, max_pages=500)
