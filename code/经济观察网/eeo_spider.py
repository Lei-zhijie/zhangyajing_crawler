import json
import os
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional
from pathlib import Path

import pandas as pd
import requests
from lxml import etree
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import urllib3

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# =========================
# 全局常量
# =========================
HOME_URL = "https://www.eeo.com.cn/"
API_URL = "https://203.107.63.9/?app=article&controller=index&action=getMoreArticle"

CRAWLER_ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = CRAWLER_ROOT / "result" / "经济观察网"
OUTPUT_FILE = OUTPUT_DIR / "经济观察网_全栏目爬取结果.xlsx"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.eeo.com.cn/",
    "Accept": "*/*",
    "Accept-Language": "zh-CN,zh;q=0.9",
    "Connection": "keep-alive",
}

# 链接接口专用头（保留原 Host）
API_HEADERS = {**HEADERS, "Host": "app.eeo.com.cn"}
# 文章详情专用头
ARTICLE_HEADERS = {
    **HEADERS,
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
}

print_lock = threading.Lock()
VERBOSE_ARTICLE_SUCCESS_LOG = False
DETAIL_PROGRESS_CHUNKS = 20


# =========================
# 通用能力（统一定义）
# =========================
def safe_print(msg: str) -> None:
    with print_lock:
        now = time.strftime("%H:%M:%S")
        print(f"[{now}] {msg}")


def create_session() -> requests.Session:
    """全局统一 Session 创建（主程序只实例化一次）"""
    session = requests.Session()

    # 轻量重试，仅处理连接级别波动，业务重试仍由 retry_get 控制
    retry_strategy = Retry(
        total=2,
        connect=2,
        read=2,
        backoff_factor=0.2,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    adapter = HTTPAdapter(max_retries=retry_strategy, pool_connections=20, pool_maxsize=20)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def retry_get(
    session: requests.Session,
    url: str,
    headers: Dict[str, str],
    params: Optional[Dict] = None,
    timeout: int = 15,
    max_retry: int = 3,
    retry_sleep: float = 1.0,
) -> Optional[requests.Response]:
    """全局统一 GET 重试函数"""
    for retry in range(max_retry):
        try:
            response = session.get(url, headers=headers, params=params, timeout=timeout, verify=False)
            response.raise_for_status()
            return response
        except (requests.exceptions.RequestException, TimeoutError) as e:
            if retry == max_retry - 1:
                safe_print(f"[WARN] 请求失败（重试{max_retry}次）：{url} | 错误：{str(e)[:120]}")
                return None
            time.sleep(retry_sleep * (retry + 1))
    return None


# =========================
# 频道与链接抓取
# =========================
def get_all_channels(session: requests.Session) -> List[Dict[str, str]]:
    """提取全部栏目（保留原 XPath 解析逻辑）"""
    channels: List[Dict[str, str]] = []

    response = retry_get(session, HOME_URL, HEADERS, timeout=15, max_retry=3, retry_sleep=1.0)
    if not response:
        return channels

    response.encoding = response.apparent_encoding or "utf-8"
    html = etree.HTML(response.text)

    nav_li_list = html.xpath('//div[@class="nav_main"]/ul/li[contains(@class, "text") and @data-id]')
    for li in nav_li_list:
        channel_id = li.xpath('./@data-id')[0] if li.xpath('./@data-id') else ""
        channel_name = li.xpath('./a/text()')[0].strip() if li.xpath('./a/text()') else ""
        channel_url = li.xpath('./a/@href')[0].strip() if li.xpath('./a/@href') else ""
        if channel_id and channel_name:
            channels.append({"name": channel_name, "channelId": channel_id, "url": channel_url})

    safe_print(f"[频道] 成功提取 {len(channels)} 个栏目")
    return channels


def crawl_channel_links(
    session: requests.Session,
    channel_id: str,
    channel_name: str,
    max_pages: int = 20,
    page_size: int = 10,
) -> List[Dict[str, str]]:
    """
    抓取单栏目文章链接。
    保留：JSONP 正则解析、prevUuid 翻页、状态码校验。
    """
    all_article_links: List[Dict[str, str]] = []
    page = 0
    prevUuid = ""
    prevPublishDate = ""

    safe_print(f"\n===== [{channel_name}] 开始抓取链接（channelId={channel_id}，page_size={page_size}，max_pages={max_pages}）=====")

    while page < max_pages:
        try:
            params = {
                "uuid": channel_id,
                "page": page,
                "pageSize": page_size,
                "prevUuid": prevUuid,
                "prevPublishDate": prevPublishDate,
                "jsoncallback": "?",
            }

            response = retry_get(
                session,
                API_URL,
                API_HEADERS,
                params=params,
                timeout=15,
                max_retry=3,
                retry_sleep=1.0,
            )
            if not response:
                page += 1
                continue

            time.sleep(1.0)
            response.encoding = "utf-8"

            # 必须保留：JSONP 正则解析逻辑
            jsonp_pattern = re.compile(r"\((.*)\)")
            match = jsonp_pattern.search(response.text)
            if not match:
                safe_print(f"[{channel_name}] 第{page}页：无 JSON 数据，停止")
                break

            json_str = match.group(1)
            json_data = json.loads(json_str)

            # 必须保留：状态码校验
            if json_data.get("code") != 200:
                safe_print(f"[{channel_name}] 第{page}页：接口异常（code={json_data.get('code')}），停止")
                break

            article_arr = json_data.get("data", [])
            if not article_arr:
                safe_print(f"[{channel_name}] 第{page}页：无数据，已爬完")
                break

            existing_urls = {item["url"] for item in all_article_links if item.get("url")}
            page_links = []
            for article in article_arr:
                article_url = article.get("url", "")
                article_title = article.get("title", "").replace("&quot;", '"')
                if article_url and article_url not in existing_urls:
                    page_links.append({"title": article_title, "url": article_url})
                    existing_urls.add(article_url)

            all_article_links.extend(page_links)
            if page % 5 == 0 or len(page_links) == 0:
                safe_print(f"[{channel_name}] 列表进度 page={page}，本页新增={len(page_links)}，累计={len(all_article_links)}")

            # 必须保留：prevUuid / prevPublishDate 翻页逻辑
            last_article = article_arr[-1]
            prevUuid = last_article.get("id", "")
            prevPublishDate = last_article.get("published", "")
            page += 1

        except json.JSONDecodeError as e:
            safe_print(f"[WARN] [{channel_name}] 第{page}页：JSON解析失败 -> {e}")
            page += 1
        except Exception as e:
            safe_print(f"[WARN] [{channel_name}] 第{page}页：未知错误 -> {e}")
            page += 1

    safe_print(f"===== [{channel_name}] 链接抓取完成，总计{len(all_article_links)}条 =====")
    return all_article_links


# =========================
# 文章详情抓取
# =========================
def crawl_article_eeo(session: requests.Session, url: str) -> Dict[str, str]:
    """
    抓取单篇正文。
    保留：XPath 正文提取、时间正则提取、exclude_keywords 广告过滤逻辑。
    """
    result = {
        "title": "",
        "publish_time": "",
        "content": "",
        "author": "",
        "url": url,
        "status": "失败",
    }

    try:
        response = retry_get(session, url, ARTICLE_HEADERS, timeout=20, max_retry=3, retry_sleep=1.0)
        if not response:
            return result

        time.sleep(1.2)
        response.encoding = response.apparent_encoding or "utf-8"
        html = etree.HTML(response.text)

        # 1) 标题
        title_ele = html.xpath('//div[@class="xd-b-left"]//h1/text()')
        if title_ele:
            result["title"] = title_ele[0].strip()

        # 2) 发布时间（保留原时间正则提取）
        time_eles = html.xpath('//div[@class="xd-b-left"]//*[self::span or self::p][contains(text(), "202")]/text()')
        if time_eles:
            time_str = ""
            time_pattern = re.compile(r"(\d{4}[-年]\d{2}[-月]\d{2}([\s:]\d{2}:\d{2})?)")
            for text in time_eles:
                match = time_pattern.search(text.strip())
                if match:
                    time_str = match.group(1)
                    break
            if time_str:
                time_str = re.sub(r"[年月日]", "-", time_str).strip("-")
                result["publish_time"] = time_str
        else:
            result["publish_time"] = "无时间"

        # 3) 作者
        author_script = re.search(r'var author="(.*?)";', response.text)
        if author_script:
            result["author"] = author_script.group(1).strip()
        else:
            author_ele = html.xpath('//div[@class="xd_zuozheinfo"]//div[@class="zuozhe"]/a/text()')
            if author_ele:
                result["author"] = author_ele[0].strip()

        # 4) 正文（保留原广告过滤关键词和容器策略）
        content_list: List[str] = []
        exclude_keywords = [
            "免责声明", "广告", "推广", "扫码", "公众号", "下载",
            "本文为广告", "图片来源", "编辑：", "校对：", "审核：", "（作者", "来源：",
        ]
        content_containers = [
            '//div[@class="xd-nr"]',
            '//div[@class="article-content"]',
            '//div[@class="content-main"]',
            '//div[contains(@class, "article-body")]',
            '//div[@id="content"]',
        ]

        for container_xpath in content_containers:
            content_eles = html.xpath(
                f'{container_xpath}//p[not(contains(@style, "display:none")) and not(contains(@class, "ad"))]//text()'
            )
            if content_eles:
                for text in content_eles:
                    clean_text = text.strip()
                    if clean_text and not any(keyword in clean_text for keyword in exclude_keywords):
                        content_list.append(clean_text)
                break

        if not content_list:
            for container_xpath in content_containers:
                all_text = html.xpath(f"{container_xpath}//text()")
                if all_text:
                    for text in all_text:
                        clean_text = text.strip()
                        if clean_text and not any(keyword in clean_text for keyword in exclude_keywords):
                            content_list.append(clean_text)
                    break

        result["content"] = "\n".join(content_list) if content_list else "无正文"

        if result["title"] and result["content"] != "无正文":
            result["status"] = "成功"

        if VERBOSE_ARTICLE_SUCCESS_LOG:
            preview = result["content"][:40] + "..." if len(result["content"]) > 40 else result["content"]
            safe_print(f"[详情] 成功：{result['title'][:25]} | 时间：{result['publish_time']} | 预览：{preview}")

    except Exception as e:
        safe_print(f"[WARN] [详情] 失败：{url} | {str(e)[:120]}")

    return result


def crawl_articles_multithread(
    session: requests.Session,
    channel_name: str,
    link_items: List[Dict[str, str]],
    max_workers: int = 5,
) -> List[Dict[str, str]]:
    """单栏目详情并发抓取"""
    if not link_items:
        return []

    total = len(link_items)
    safe_print(f"[{channel_name}] 开始并发抓取详情，总数={total}，线程={max_workers}")

    results: List[Dict[str, str]] = []
    success_count = 0
    fail_count = 0
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_url = {}
        for item in link_items:
            article_url = item.get("url", "")
            if not article_url:
                continue
            future = executor.submit(crawl_article_eeo, session, article_url)
            future_to_url[future] = article_url

        done = 0
        progress_step = max(1, len(future_to_url) // DETAIL_PROGRESS_CHUNKS)
        for future in as_completed(future_to_url):
            done += 1
            url = future_to_url[future]
            try:
                data = future.result()
                if data.get("status") == "成功":
                    success_count += 1
                else:
                    fail_count += 1
            except Exception as e:
                data = {
                    "title": "",
                    "publish_time": "",
                    "content": "",
                    "author": "",
                    "url": url,
                    "status": f"失败: {e}",
                }
                fail_count += 1
            results.append(data)
            if done == len(future_to_url) or done % progress_step == 0:
                safe_print(
                    f"[{channel_name}] 详情进度 {done}/{len(future_to_url)} "
                    f"(成功={success_count}, 失败={fail_count})"
                )

    safe_print(f"[{channel_name}] 详情抓取完成：成功={success_count}，失败={fail_count}")
    return results


# =========================
# Excel 保存
# =========================
def sanitize_sheet_name(name: str) -> str:
    """去特殊字符并限制 31 位"""
    cleaned = re.sub(r"[\\/*?:\[\]]", "", name)
    cleaned = cleaned.replace(":", "").replace("'", "")
    cleaned = cleaned.strip()
    return cleaned[:31] if len(cleaned) > 31 else (cleaned or "Sheet")


def save_all_channels_to_excel(all_channel_results: Dict[str, List[Dict[str, str]]], file_path: str = OUTPUT_FILE) -> None:
    os.makedirs(os.path.dirname(file_path), exist_ok=True)

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        for channel_name, article_results in all_channel_results.items():
            rows = []
            for info in article_results:
                rows.append(
                    {
                        "栏目名称": channel_name,
                        "发布时间": info.get("publish_time", "无"),
                        "文章标题": info.get("title", "抓取失败"),
                        "文章作者": info.get("author", "无"),
                        "文章正文": info.get("content", "抓取失败"),
                        "文章URL": info.get("url", ""),
                        "抓取状态": info.get("status", "失败"),
                    }
                )

            sheet_name = sanitize_sheet_name(channel_name)
            pd.DataFrame(rows).to_excel(writer, sheet_name=sheet_name, index=False)

    safe_print(f"\n✅ 全部栏目结果已保存：{file_path}（共 {len(all_channel_results)} 个Sheet）")


# =========================
# 主流程
# =========================
def main(max_pages: int = 20, page_size: int = 10, max_workers: int = 5) -> None:
    safe_print("=====【经济观察网】全栏目爬取启动 =====")

    # 强制要求：主程序只实例化一次 Session
    session = create_session()
    try:
        channels = get_all_channels(session)
        channels.insert(0, {"name": "快讯", "channelId": "13fc583f24f64b248fe42ebc71cdec87"})
        if not channels:
            safe_print("❌ 未提取到任何栏目，程序终止")
            return

        all_channel_results: Dict[str, List[Dict[str, str]]] = {}

        for channel in channels:
            channel_name = channel.get("name", "未命名栏目")
            channel_id = channel.get("channelId", "")
            if not channel_id:
                safe_print(f"[{channel_name}] 缺少 channelId，跳过")
                continue

            time.sleep(1.5)
            links = crawl_channel_links(session, channel_id, channel_name, max_pages=max_pages, page_size=page_size)
            if not links:
                safe_print(f"[{channel_name}] 无有效链接，跳过详情")
                all_channel_results[channel_name] = []
                continue

            article_results = crawl_articles_multithread(
                session=session,
                channel_name=channel_name,
                link_items=links,
                max_workers=max_workers,
            )
            all_channel_results[channel_name] = article_results
            success_count = sum(1 for item in article_results if item.get("status") == "成功")
            fail_count = len(article_results) - success_count
            safe_print(
                f"[{channel_name}] 栏目完成：详情条数={len(article_results)}，成功={success_count}，失败={fail_count}"
            )
            safe_print("-" * 80)

        if all_channel_results:
            save_all_channels_to_excel(all_channel_results, file_path=OUTPUT_FILE)
        else:
            safe_print("❌ 无任何栏目抓取到有效内容，未生成 Excel")

        safe_print("=====【经济观察网】全栏目爬取完成 =====")
    finally:
        session.close()


if __name__ == "__main__":
    main(max_pages=500, page_size=10, max_workers=5)


