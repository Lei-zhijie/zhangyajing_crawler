import os
import re
import time
import random
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional
from urllib.parse import urlparse
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup
from lxml import etree
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# =========================
# 全局配置
# =========================
BASE_URL = "https://www.caixin.com"
CRAWLER_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = CRAWLER_ROOT / "result" / "财新网"
MAX_WORKERS = 5
MAX_RETRIES = 3
REQUEST_INTERVAL = (1.0, 2.0)
TIMEOUT = 15

CHANNELS = [
    "https://economy.caixin.com/",
    "https://finance.caixin.com/",
    "https://companies.caixin.com/",
    "https://china.caixin.com/",
    "https://international.caixin.com/",
    "https://opinion.caixin.com/",
    "https://blog.caixin.com/",
    "https://photos.caixin.com/",
    "https://video.caixin.com/",
    "https://en.caixin.com/",
    "https://mini.caixin.com/",
    "https://weekly.caixin.com/",
    "https://www.caixin.com/tech/",
    "https://www.caixin.com/property/",
    "https://www.caixin.com/auto/",
    "https://www.caixin.com/consumer/",
    "https://www.caixin.com/energy/",
    "https://www.caixin.com/health/",
    "https://science.caixin.com/",
    "https://www.caixin.com/livelihood/",
    "https://www.caixin.com/esg/",
    "https://datanews.caixin.com/",
    "https://bijiao.caixin.com/",
    "https://cnreform.caixin.com/",
    "https://topics.caixin.com/",
    "https://www.caixin.com/obituary/",
]

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Edge/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_3) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Firefox/123.0 Safari/537.36",
]

HEADERS = {
    "User-Agent": USER_AGENTS[0],
    "Accept-Language": "zh-CN,zh;q=0.9",
    "Referer": BASE_URL,
}

print_lock = threading.Lock()


# =========================
# 通用工具
# =========================
def safe_print(msg: str) -> None:
    with print_lock:
        print(msg)


def create_session() -> requests.Session:
    """全局 Session（主流程只实例化一次）+ Retry 连接复用。"""
    session = requests.Session()
    retry = Retry(
        total=2,
        connect=2,
        read=2,
        backoff_factor=0.3,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=20, pool_maxsize=20)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def retry_get(
    session: requests.Session,
    url: str,
    headers: Dict[str, str],
    timeout: int = TIMEOUT,
    max_retry: int = MAX_RETRIES,
    retry_sleep: float = 1.0,
) -> Optional[requests.Response]:
    for retry_idx in range(max_retry):
        try:
            resp = session.get(url, headers=headers, timeout=timeout)
            resp.raise_for_status()
            return resp
        except requests.exceptions.RequestException as e:
            if retry_idx == max_retry - 1:
                safe_print(f"请求失败（重试{max_retry}次）：{url} | 错误：{str(e)[:120]}")
                return None
            time.sleep(retry_sleep * (retry_idx + 1))
    return None


def extract_channel_name(channel_url: str) -> str:
    """根据频道 URL 生成友好频道名。"""
    channel_map = {
        "economy.caixin.com": "经济频道",
        "finance.caixin.com": "金融频道",
        "companies.caixin.com": "公司频道",
        "china.caixin.com": "政经频道",
        "international.caixin.com": "国际频道",
        "opinion.caixin.com": "观点频道",
        "blog.caixin.com": "博客频道",
        "photos.caixin.com": "图片频道",
        "video.caixin.com": "视频频道",
        "en.caixin.com": "英文频道",
        "mini.caixin.com": "迷你频道",
        "weekly.caixin.com": "周刊频道",
        "science.caixin.com": "科学频道",
        "datanews.caixin.com": "数据频道",
        "bijiao.caixin.com": "比较频道",
        "cnreform.caixin.com": "改革频道",
        "topics.caixin.com": "专题频道",
    }

    for domain, name in channel_map.items():
        if domain in channel_url:
            return name

    # 处理 www.caixin.com 下的二级路径频道
    parsed = urlparse(channel_url)
    path = parsed.path.strip("/")
    if parsed.netloc == "www.caixin.com" and path:
        return f"{path}频道"

    return parsed.netloc or "其他频道"


def sanitize_filename(name: str) -> str:
    sanitized = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
    return sanitized[:120] if len(sanitized) > 120 else sanitized


# =========================
# 链接抓取（保留原 BeautifulSoup 逻辑）
# =========================
def is_link_allowed(url: str) -> bool:
    """检查链接是否符合 robots 约束（保留核心逻辑）。"""
    disallowed_patterns = [
        r"/100923808\.html",
        r"/\?$",
        r"/\?.*",
        r"/\?NOJP",
        r"/\?.*=.*",
    ]
    for pattern in disallowed_patterns:
        if re.search(pattern, url):
            return False
    return True


def get_channel_articles(session: requests.Session, channel_url: str) -> List[str]:
    """抓取单个频道公开文章链接（内存返回，不落地 txt）。"""
    headers = {**HEADERS, "User-Agent": random.choice(USER_AGENTS)}
    resp = retry_get(session, channel_url, headers=headers, timeout=TIMEOUT, max_retry=MAX_RETRIES, retry_sleep=1.0)
    if not resp:
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    articles: List[str] = []

    for a_tag in soup.find_all("a", href=True):
        link = a_tag["href"]
        if (
            link.startswith("https://")
            and "caixin" in link
            and "?" not in link
            and any(keyword in link for keyword in [".html", "/2026-"])
            and is_link_allowed(link)
        ):
            articles.append(link.split("#")[0])

    # 有序去重
    return list(dict.fromkeys(articles))


# =========================
# 正文抓取（保留原 XPath + 清洗逻辑）
# =========================
def fetch_page_content(session: requests.Session, url: str) -> Optional[str]:
    """获取网页内容（保留 robots 检查 + 重试 + 防封禁 sleep）。"""
    if not is_link_allowed(url):
        safe_print(f"跳过 robots 禁止链接：{url}")
        return None

    time.sleep(random.uniform(*REQUEST_INTERVAL))
    headers = {**HEADERS, "User-Agent": random.choice(USER_AGENTS)}
    resp = retry_get(session, url, headers=headers, timeout=TIMEOUT, max_retry=MAX_RETRIES, retry_sleep=1.0)
    if not resp:
        return None

    resp.encoding = resp.apparent_encoding or "utf-8"
    return resp.text


def extract_article_data(html_content: str, url: str, channel_name: str) -> Optional[Dict[str, str]]:
    """提取单篇文章数据（保留标题/作者/时间/正文 XPath 与清洗逻辑）。"""
    if not html_content:
        return None

    tree = etree.HTML(html_content)
    data = {"频道名称": channel_name, "网页链接": url}

    # 1. 标题
    title = tree.xpath('//div[@id="conTit"]/h1/text()')
    if title:
        data["标题"] = "".join(title).strip()
    else:
        title = tree.xpath("//title/text()")
        data["标题"] = (
            "".join(title)
            .strip()
            .replace("_财新数据通频道_财新网", "")
            .replace("_财新网", "")
            if title
            else ""
        )

    # 2. 作者
    author = tree.xpath('//div[@class="top-author"]/text()')
    if author:
        data["作者"] = "".join(author).strip().replace("文｜", "").replace("财新数据 ", "")
    else:
        author = tree.xpath('//span[@id="author_baidu"]/text()')
        data["作者"] = "".join(author).strip().replace("作者：", "") if author else ""

    # 3. 发布时间
    publish_time = tree.xpath('//div[@id="artInfo"]/text()')
    if publish_time:
        time_str = "".join(publish_time).strip()
        time_match = re.search(r"(\d{4}年\d{2}月\d{2}日?\s?\d{2}:\d{2})", time_str)
        data["发布时间"] = time_match.group(1) if time_match else time_str
    else:
        publish_time = tree.xpath('//span[@id="pubtime_baidu"]/text()')
        data["发布时间"] = "".join(publish_time).strip() if publish_time else ""

    # 4. 来源
    source = tree.xpath('//span[@id="source_baidu"]/text()')
    data["来源"] = "".join(source).strip().replace("来源：", "") if source else "财新网"

    # 5. 正文
    content = tree.xpath('//div[@id="Main_Content_Val"]//text() | //div[@class="text"]//text()')
    if content:
        clean_content = [line.strip() for line in content if line.strip()]
        data["正文"] = "\n".join(clean_content)
    else:
        data["正文"] = ""

    if not data["标题"] and not data["正文"]:
        return None

    return data


def crawl_single_article(session: requests.Session, channel_name: str, link: str) -> Optional[Dict[str, str]]:
    html = fetch_page_content(session, link)
    return extract_article_data(html, link, channel_name)


def crawl_channel_articles(session: requests.Session, channel_name: str, links: List[str]) -> List[Dict[str, str]]:
    """频道内并发抓取详情。"""
    safe_print(f"\n开始抓取 [{channel_name}]，链接数：{len(links)}")
    if not links:
        return []

    results: List[Dict[str, str]] = []
    fail_count = 0

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_link = {
            executor.submit(crawl_single_article, session, channel_name, link): link
            for link in links
        }
        total = len(future_to_link)
        done = 0
        for future in as_completed(future_to_link):
            done += 1
            link = future_to_link[future]
            try:
                article_data = future.result()
                if article_data:
                    results.append(article_data)
                    safe_print(f"[{channel_name}] {done}/{total} 成功：{article_data['标题'][:30]}")
                else:
                    fail_count += 1
                    safe_print(f"[{channel_name}] {done}/{total} 失败：{link}")
            except Exception as e:
                fail_count += 1
                safe_print(f"[{channel_name}] {done}/{total} 异常：{link} | {str(e)[:100]}")

    safe_print(f"[{channel_name}] 完成：成功 {len(results)}，失败 {fail_count}")
    return results


# =========================
# 输出（直接每频道一个文件）
# =========================
def save_channel_to_excel(channel_name: str, data_list: List[Dict[str, str]]) -> Optional[str]:
    if not data_list:
        return None

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    output_name = f"{sanitize_filename(channel_name)}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_name)

    columns = ["频道名称", "标题", "作者", "发布时间", "来源", "正文", "网页链接"]
    df = pd.DataFrame(data_list, columns=columns)
    df.to_excel(output_path, index=False, engine="openpyxl")
    return output_path


# =========================
# 主流程
# =========================
def main() -> None:
    start_time = time.time()
    safe_print("=" * 80)
    safe_print("财新网爬虫启动（三合一：链接抓取 + 正文抓取 + 分频道直接落盘）")
    safe_print("=" * 80)

    session = create_session()
    try:
        total_channels = 0
        total_links = 0
        total_articles = 0

        for channel_url in CHANNELS:
            channel_name = extract_channel_name(channel_url)
            safe_print(f"\n抓取频道链接：{channel_name} | {channel_url}")

            links = get_channel_articles(session, channel_url)
            total_channels += 1
            total_links += len(links)
            safe_print(f"[{channel_name}] 获取到 {len(links)} 条候选链接")

            # 频道间防封禁间隔
            time.sleep(1.0)

            channel_data = crawl_channel_articles(session, channel_name, links)
            total_articles += len(channel_data)

            output_path = save_channel_to_excel(channel_name, channel_data)
            if output_path:
                safe_print(f"[{channel_name}] 已保存：{output_path}")
            else:
                safe_print(f"[{channel_name}] 无有效数据，未生成文件")

            time.sleep(1.0)

        cost_minutes = (time.time() - start_time) / 60
        safe_print("\n" + "=" * 80)
        safe_print(f"完成：频道 {total_channels} 个，链接 {total_links} 条，文章 {total_articles} 篇")
        safe_print(f"输出目录：{OUTPUT_DIR}")
        safe_print(f"总耗时：{cost_minutes:.2f} 分钟")
        safe_print("=" * 80)

    finally:
        session.close()


if __name__ == "__main__":
    main()


